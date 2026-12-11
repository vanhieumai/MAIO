/**
 * MAIO — Phân hệ Quản lý Văn phòng
 * Chức năng:
 *  - 01. Chấm công & Chấm ăn ca theo tháng (lưu lịch sử & xuất Excel theo mẫu kèm ảnh chữ ký)
 *  - 02. KPI Tuần (Bảng tổng hợp + Đánh giá chi tiết từng nhân sự & xuất Excel theo mẫu)
 *  - 03. KPI Tháng (Bảng tổng hợp xếp loại + Bảng đánh giá chi tiết từng nhân sự & xuất Excel)
 *  - 04. Thiết lập & Dữ liệu đầu vào (Công ty, Dự án, Địa điểm, Nhân sự, STK, Ngân hàng, Người ký & Chữ ký)
 *  - Tự động lưu LocalStorage theo tài khoản & đồng bộ lên MAIO_Data/02_QuanLy_VanPhong/office_data.json
 */

import { gdrive } from '../../core/gdrive.js?v=6.9';

const ATT_CODES = [
  { code: 'x', label: 'x — Đi làm (1 công)', short: 'x' },
  { code: '/', label: '/ — Làm nửa ngày (0.5)', short: '/' },
  { code: 'P', label: 'P — Nghỉ có phép', short: 'P' },
  { code: 'N', label: 'N — Nghỉ cả ngày', short: 'N' },
  { code: 'NL', label: 'NL — Nghỉ lễ, tết', short: 'NL' },
  { code: 'NH', label: 'NH — Nghỉ hè công ty', short: 'NH' },
  { code: '', label: 'Trống — CN / Không ăn ca', short: 'Xóa' },
];

const WEEKDAY_LABELS = ['CN', 'T2', 'T3', 'T4', 'T5', 'T6', 'T7'];

const DEFAULT_KPI_GRADING_SCALE = [
  { label: 'AA', minScore: 95, desc: 'Xuất sắc (95 ÷ 100)' },
  { label: 'A', minScore: 80, desc: 'Hoàn thành tốt (80 ÷ 94)' },
  { label: 'B', minScore: 70, desc: 'Hoàn thành (70 ÷ 79)' },
  { label: 'C', minScore: 50, desc: 'Cần cố gắng (50 ÷ 69)' },
  { label: 'D', minScore: 0, desc: 'Không đạt (< 50)' },
];

const DEFAULT_KPI_EVAL_CONFIG = {
  qtyMax: 35,
  qualMax: 35,
  timeMax: 10,
  ruleMax: 10,
  coopMax: 10,
  skipGradeForDirector: false,
};

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, '0')}-${String(d.getDate()).padStart(2, '0')}`;
}

function currentMonthIso() {
  return todayIso().slice(0, 7);
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function colLetter(colNumber) {
  let n = Number(colNumber);
  let s = '';
  while (n > 0) {
    const rem = (n - 1) % 26;
    s = String.fromCharCode(65 + rem) + s;
    n = Math.floor((n - 1) / 26);
  }
  return s;
}

function getDaysInMonth(ym) {
  const [y, m] = String(ym || currentMonthIso()).split('-').map(Number);
  if (!y || !m) return 30;
  return new Date(y, m, 0).getDate();
}

function getDayOfWeekLabel(ym, day) {
  const [y, m] = String(ym).split('-').map(Number);
  const dow = new Date(y, m - 1, day).getDay();
  return { dow, label: WEEKDAY_LABELS[dow], isSunday: dow === 0 };
}

function formatDateVN(iso) {
  if (!iso) return '—';
  const [y, m, d] = String(iso).slice(0, 10).split('-');
  if (!y || !m || !d) return iso;
  return `${d}/${m}/${y}`;
}

function formatMoney(val) {
  return `${Math.round(Number(val) || 0).toLocaleString('vi-VN')} đ`;
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function buildDefaultEmployees() {
  const baseFieldTasks = [
    { title: 'Giám sát tiến độ, Kiểm tra nghiệm thu các công tác thi công trên công trường, Vật liệu đầu vào.', weight: 0.6 },
    { title: 'Kiểm tra các hồ sơ đệ trình phê duyệt, Kiểm duyệt bản vẽ shopdrawing, BPTC.', weight: 0.1 },
    { title: 'Kiểm tra ký duyệt hồ sơ chất lượng, Hồ sơ vật liệu đầu vào.', weight: 0.25 },
    { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng.', weight: 0.05 },
  ];
  return [
    {
      id: 'EMP-01',
      name: 'Nguyễn Hiếu Thảo',
      role: 'Trưởng ban ĐHDA',
      bankAccount: '',
      bankName: 'BIDV',
      includeAttendance: false,
      active: true,
      kpiTasks: [
        { title: 'Điều hành, kiểm soát biện pháp thi công - tiến độ - chất lượng - khối lượng - thanh toán…vv toàn bộ dự án', weight: 0.7 },
        { title: 'Họp điều phối với CĐT/ TVGS/ TVQLDA về công tác thi công dự án', weight: 0.1 },
        { title: 'Tham gia kiểm tra giám sát chất lượng thi công hiện trường', weight: 0.15 },
        { title: 'Báo cáo tuần/ tháng/ sản lượng..vv', weight: 0.05 },
      ],
    },
    { id: 'EMP-02', name: 'Nguyễn Sỹ Minh', role: 'Kỹ sư cơ điện', bankAccount: '8813837629', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: [
      { title: 'Giám sát tiến độ, Kiểm tra nghiệm thu các công tác thi công trên công trường, Vật liệu đầu vào.', weight: 0.25 },
      { title: 'Lập các hồ sơ đệ trình phê duyệt vật tư; kiểm tra các đệ trình phê duyệt của nhà thầu; kiểm duyệt bản vẽ shopdrawing, BPTC.', weight: 0.5 },
      { title: 'Kiểm tra ký duyệt hồ sơ chất lượng; Kiểm tra khối lượng, hồ sơ thanh toán tháng.', weight: 0.2 },
      { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng', weight: 0.05 },
    ] },
    { id: 'EMP-03', name: 'Mai Văn Hiếu', role: 'Kỹ sư QS', bankAccount: '2206977187', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: [
      { title: 'Kiểm tra, xác nhận khối lượng hoàn thành, phát sinh của các nhà thầu.', weight: 0.4 },
      { title: 'Kiểm tra, xác nhận hồ sơ thanh toán của các nhà thầu. Lập hồ sơ thanh toán với CĐT.', weight: 0.3 },
      { title: 'Theo dõi, lập báo cáo sản lượng, thanh toán với nhà thầu và với CĐT.', weight: 0.25 },
      { title: 'Các công việc khác theo phân công từ chỉ huy trưởng.', weight: 0.05 },
    ] },
    { id: 'EMP-04', name: 'Nguyễn Đức Thành', role: 'Kỹ sư hiện trường', bankAccount: '2111438355', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: baseFieldTasks.map((t) => ({ ...t })) },
    { id: 'EMP-05', name: 'Nguyễn Trung Kiên', role: 'Kỹ sư cơ điện', bankAccount: '8853836847', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: [
      { title: 'Kiểm tra, nghiệm thu các công tác thi công trên công trường. Phối hợp tiến độ các hạng mục XLNT, điện lực,…', weight: 0.25 },
      { title: 'Kiểm tra hệ thống bản vẽ shop drawing tuyến, khối lượng (tuyến ống, thang máng cáp, điện, xử lý nước thải...)', weight: 0.5 },
      { title: 'Kiểm tra hồ sơ chất lượng, khối lượng dự án CHC1.', weight: 0.2 },
      { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng', weight: 0.05 },
    ] },
    { id: 'EMP-06', name: 'Nguyễn Việt Tuấn', role: 'Kỹ sư hiện trường', bankAccount: '8863839549', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: [
      { title: 'Triển khai bản vẽ Shopdrawing hoàn thiện', weight: 0.8 },
      { title: 'Tập hợp hồ sơ, giám sát kiểm tra công tác an toàn và vệ sinh công trường', weight: 0.2 },
      { title: 'Kiểm tra ký duyệt hồ sơ chất lượng, Hồ sơ vật liệu đầu vào.', weight: 0 },
      { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng', weight: 0 },
    ] },
    { id: 'EMP-07', name: 'Vi Hồng Sơn', role: 'Kỹ sư hiện trường', bankAccount: '8823839547', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: [
      { title: 'Giám sát tiến độ, Kiểm tra nghiệm thu các công tác thi công trên công trường, Vật liệu đầu vào.', weight: 0.74 },
      { title: 'Kiểm tra các hồ sơ đệ trình phê duyệt, Kiểm duyệt bản vẽ shopdrawing, BPTC.', weight: 0.1 },
      { title: 'Kiểm tra ký duyệt hồ sơ chất lượng; Kiểm tra khối lượng, hồ sơ thanh toán tháng.', weight: 0.12 },
      { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng', weight: 0.04 },
    ] },
    { id: 'EMP-08', name: 'Nguyễn Ngọc Tú', role: 'Kỹ sư hiện trường', bankAccount: '1252301665', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: baseFieldTasks.map((t) => ({ ...t })) },
    { id: 'EMP-09', name: 'Đỗ Quang Hưng', role: 'Kỹ sư hiện trường', bankAccount: '8803836148', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: baseFieldTasks.map((t) => ({ ...t })) },
    { id: 'EMP-10', name: 'Nguyễn Xuân Tùng', role: 'Kỹ sư hiện trường', bankAccount: '8834240365', bankName: 'BIDV', includeAttendance: true, active: true, kpiTasks: baseFieldTasks.map((t) => ({ ...t })) },
  ];
}

function buildNov2026AttendanceSeed() {
  const ym = '2026-11';
  const daysCount = 30;
  const empIds = ['EMP-02', 'EMP-03', 'EMP-04', 'EMP-05', 'EMP-06', 'EMP-07', 'EMP-08', 'EMP-09', 'EMP-10'];
  const records = {};
  empIds.forEach((empId) => {
    const workDays = {};
    const mealDays = {};
    for (let d = 1; d <= daysCount; d++) {
      const k = pad2(d);
      const { isSunday } = getDayOfWeekLabel(ym, d);
      if (empId === 'EMP-07' && d >= 16 && d <= 29) {
        workDays[k] = isSunday ? '' : 'P';
        mealDays[k] = 'P';
      } else {
        workDays[k] = isSunday ? '' : 'x';
        mealDays[k] = 'x';
      }
    }
    records[empId] = { workDays, mealDays };
  });
  return {
    month: ym,
    mealPrice: 50000,
    records,
    leaveForms: [
      {
        id: 'LEAVE-202611-VHS',
        empId: 'EMP-07',
        empName: 'Vi Hồng Sơn',
        fromDate: '2026-11-17',
        toDate: '2026-11-29',
        note: 'Nghỉ phép năm (10 ngày phép năm — chăm sóc mẹ bị ngã ốm)',
        fileName: 'Don_xin_nghi_phep_Vi_Hong_Son_T11_2026.jpg',
        mimeType: 'image/jpeg',
        driveFileId: '',
        webViewLink: '',
        uploadedAt: '2026-11-13T08:10:00.000Z',
      },
    ],
    updatedAt: '2026-11-30T10:00:00.000Z',
  };
}

function buildNov2026MonthlyKpiSeed() {
  const emps = buildDefaultEmployees();
  const scoresByEmp = {
    'EMP-01': { qty: [0.93, 0.90, 0.91, 0.92], qual: [0.91, 0.90, 0.90, 0.91], time: [29, 30, 30, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-02': { qty: [0.70, 0.73, 0.71, 0.73], qual: [0.73, 0.70, 0.70, 0.72], time: [29, 28, 29, 28], rule: [28, 28, 28, 'tốt'] },
    'EMP-03': { qty: [0.92, 0.93, 0.90, 0.92], qual: [0.93, 0.92, 0.93, 0.93], time: [29, 29, 30, 29], rule: [30, 30, 30, 'tốt'] },
    'EMP-04': { qty: [0.71, 0.72, 0.73, 0.70], qual: [0.72, 0.73, 0.71, 0.70], time: [29, 28, 29, 28], rule: [28, 28, 28, 'tốt'] },
    'EMP-05': { qty: [0.90, 0.92, 0.90, 0.93], qual: [0.91, 0.92, 0.91, 0.91], time: [30, 30, 30, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-06': { qty: [0.90, 0.93, 0.93, 0.92], qual: [0.92, 0.92, 0.92, 0.92], time: [30, 30, 29, 29], rule: [30, 30, 30, 'tốt'] },
    'EMP-07': { qty: [0.91, 0.93, 0.91, 0.93], qual: [0.93, 0.93, 0.93, 0.91], time: [29, 29, 30, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-08': { qty: [0.92, 0.92, 0.92, 0.92], qual: [0.90, 0.90, 0.93, 0.91], time: [29, 30, 30, 29], rule: [30, 30, 30, 'tốt'] },
    'EMP-09': { qty: [0.92, 0.91, 0.92, 0.92], qual: [0.92, 0.92, 0.91, 0.90], time: [29, 30, 29, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-10': { qty: [0.73, 0.70, 0.73, 0.70], qual: [0.70, 0.73, 0.71, 0.72], time: [29, 28, 29, 28], rule: [28, 28, 28, 'tốt'] },
  };
  const evaluations = {};
  emps.forEach((emp) => {
    const sc = scoresByEmp[emp.id];
    const tasks = emp.kpiTasks || [];
    evaluations[emp.id] = {
      qtyRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: 1, actual: sc.qty[i] })),
      qualRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: 1, actual: sc.qual[i] })),
      timeRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: 30, actual: sc.time[i] })),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: 30, actual: sc.rule[0] },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: 30, actual: sc.rule[1] },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: 30, actual: sc.rule[2] },
        { title: 'Thái độ làm việc', weight: 0.25, unit: 'Tháng', plan: 'tốt', actual: sc.rule[3] },
      ],
      coopRow: { weight: 1, unit: 'Tháng', plan: 'tốt', actual: 'tốt' },
    };
  });
  return {
    month: '2026-11',
    evalDate: '2026-11-30',
    evaluations,
  };
}

function buildOct2026AttendanceSeed() {
  const ym = '2026-10';
  const daysCount = 31;
  const empIds = ['EMP-02', 'EMP-03', 'EMP-04', 'EMP-05', 'EMP-06', 'EMP-07', 'EMP-08', 'EMP-09', 'EMP-10'];
  const records = {};
  empIds.forEach((empId) => {
    const workDays = {};
    const mealDays = {};
    let startDay = 1;
    if (empId === 'EMP-08') startDay = 10; // Nguyễn Ngọc Tú bắt đầu từ 10/10
    if (empId === 'EMP-09' || empId === 'EMP-10') startDay = 19; // Đỗ Quang Hưng, Nguyễn Xuân Tùng từ 19/10
    for (let d = 1; d <= daysCount; d++) {
      const k = pad2(d);
      const { isSunday } = getDayOfWeekLabel(ym, d);
      if (d < startDay) {
        workDays[k] = '';
        mealDays[k] = '';
      } else {
        workDays[k] = isSunday ? '' : 'x';
        mealDays[k] = 'x';
      }
    }
    records[empId] = { workDays, mealDays };
  });
  return {
    month: ym,
    mealPrice: 50000,
    records,
    leaveForms: [],
    updatedAt: '2026-10-31T10:00:00.000Z',
  };
}

function buildOct2026MonthlyKpiSeed() {
  const emps = buildDefaultEmployees();
  const cfgByEmp = {
    'EMP-01': { qty: [0.92, 0.93, 0.92, 0.90], qual: [0.91, 0.92, 0.91, 0.90], timePlan: 31, time: [30, 30, 30, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-02': { qty: [0.90, 0.93, 0.90, 0.90], qual: [0.90, 0.90, 0.93, 0.90], timePlan: 31, time: [30, 29, 29, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-03': { qty: [0.91, 0.90, 0.91, 0.91], qual: [0.92, 0.90, 0.90, 0.90], timePlan: 31, time: [29, 30, 29, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-04': { qty: [0.93, 0.93, 0.91, 0.93], qual: [0.93, 0.91, 0.93, 0.90], timePlan: 31, time: [30, 29, 30, 29], rule: [31, 31, 31, 'tốt'] },
    'EMP-05': { qty: [0.90, 0.91, 0.92, 0.91], qual: [0.90, 0.91, 0.92, 0.91], timePlan: 31, time: [30, 29, 30, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-06': { weights: [0.7, 0.3, 0, 0], qty: [0.90, 0.90, 0, 0], qual: [0.90, 0.90, 0, 0], timePlan: 31, time: [31, 31, 31, 31], rule: [31, 31, 31, 'tốt'] },
    'EMP-07': { weights: [0.7, 0.12, 0.12, 0.06], qty: [0.92, 0.91, 0.91, 0.91], qual: [0.93, 0.92, 0.91, 0.92], timePlan: 31, time: [31, 18, 15, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-08': { weights: [0.7, 0.12, 0.12, 0.06], qty: [0.91, 0.90, 0.91, 0.93], qual: [0.93, 0.93, 0.92, 0.93], timePlan: 21, time: [21, 19, 15, 21], rule: [21, 21, 21, 'tốt'] },
    'EMP-09': { qty: [1, 1, 1, 1], qual: [1, 1, 1, 1], timePlan: 31, time: [31, 31, 31, 31], rule: [31, 31, 31, 'tốt'] },
    'EMP-10': { qty: [0.92, 0.92, 0.92, 0.91], qual: [0.91, 0.91, 0.91, 0.91], timePlan: 31, time: [31, 31, 31, 31], rule: [31, 31, 31, 'tốt'], coopActual: 0.9 },
  };
  const evaluations = {};
  emps.forEach((emp) => {
    const sc = cfgByEmp[emp.id];
    const tasks = emp.kpiTasks || [];
    const getW = (i, defW) => (Array.isArray(sc.weights) ? sc.weights[i] : defW);
    evaluations[emp.id] = {
      qtyRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qty[i] })),
      qualRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qual[i] })),
      timeRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: sc.timePlan, actual: sc.time[i] })),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[0] },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[1] },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[2] },
        { title: 'Thái độ làm việc', weight: 0.25, unit: 'Tháng', plan: 'tốt', actual: sc.rule[3] },
      ],
      coopRow: sc.coopActual !== undefined
        ? { weight: 1, unit: 'Tháng', plan: 1, actual: sc.coopActual }
        : { weight: 1, unit: 'Tháng', plan: 'tốt', actual: 'tốt' },
    };
  });
  return {
    month: '2026-10',
    evalDate: '2026-10-31',
    evaluations,
  };
}

function buildSep2026EmployeesSeed() {
  return buildDefaultEmployees().slice(0, 7);
}

function buildSep2026AttendanceSeed() {
  const ym = '2026-09';
  const daysCount = 30;
  const empIds = ['EMP-02', 'EMP-03', 'EMP-04', 'EMP-05', 'EMP-06', 'EMP-07'];
  const records = {};
  empIds.forEach((empId) => {
    const workDays = {};
    const mealDays = {};
    const startDay = (empId === 'EMP-06' || empId === 'EMP-07') ? 21 : 1; // Tuấn, Sơn từ 21/09
    for (let d = 1; d <= daysCount; d++) {
      const k = pad2(d);
      const { isSunday } = getDayOfWeekLabel(ym, d);
      if (d < startDay) {
        workDays[k] = '';
        mealDays[k] = '';
      } else {
        workDays[k] = isSunday ? '' : 'x';
        mealDays[k] = 'x';
      }
    }
    records[empId] = { workDays, mealDays };
  });
  return {
    month: ym,
    mealPrice: 50000,
    records,
    leaveForms: [],
    updatedAt: '2026-09-30T10:00:00.000Z',
  };
}

function buildSep2026MonthlyKpiSeed() {
  const emps = buildSep2026EmployeesSeed();
  const cfgByEmp = {
    'EMP-01': { qty: [0.93, 0.90, 0.91, 0.90], qual: [0.93, 0.91, 0.93, 0.92], timePlan: 30, time: [29, 29, 29, 29], rule: [30, 30, 30, 'tốt'] },
    'EMP-02': { qty: [0.93, 0.91, 0.90, 0.92], qual: [0.90, 0.91, 0.92, 0.93], timePlan: 30, time: [29, 30, 30, 29], rule: [30, 30, 30, 'tốt'] },
    'EMP-03': { qty: [0.90, 0.90, 0.90, 0.93], qual: [0.93, 0.91, 0.90, 0.92], timePlan: 30, time: [29, 30, 29, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-04': { qty: [0.92, 0.90, 0.93, 0.90], qual: [0.92, 0.92, 0.93, 0.92], timePlan: 30, time: [29, 29, 30, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-05': { weights: [0.20, 0.55, 0.20, 0.05], qty: [0.92, 0.93, 0.92, 0.90], qual: [0.92, 0.91, 0.90, 0.93], timePlan: 30, time: [30, 29, 29, 30], rule: [30, 30, 30, 'tốt'] },
    'EMP-06': {
      customTasks: [
        { title: 'Tính toán khối lượng công trình NOXH Yên Sở', weight: 0.20 },
        { title: 'Lập biện pháp thi công NOXH Yên Sở', weight: 0.15 },
        { title: 'Lập biện pháp thi công NOXH Yên Sở để trình thẩm tra', weight: 0.10 },
        { title: 'Tham gia lập hồ sơ mời thầu NOXH Yên Sở', weight: 0.10 },
        { title: 'Lập và điều chỉnh tiến độ thi công NOXH Yên Sở', weight: 0.10 },
        { title: 'Kiểm tra biện pháp thi công với các đơn vị thầu phụ', weight: 0.10 },
        { title: 'Lập shopdrawing hoàn thiện CHC1', weight: 0.25 },
      ],
      qty: [1, 0.9, 0.9, 1, 0.9, 0.9, 1],
      qual: [1, 0.9, 0.9, 1, 0.9, 0.9, 1],
      timePlan: 100,
      time: [91, 91, 91, 91, 91, 91, 91],
      rulePlan: 30,
      rule: [30, 30, 30, 'tốt'],
      coopActual: 0.9,
    },
    'EMP-07': {
      customTasks: [
        { title: 'Theo dõi nghiệm thu báo lịch thí nghiệm nén mẫu bê tông R28 các cọc Đại trà - NOXH Yên Sở', weight: 0.12 },
        { title: 'Theo dõi nghiệm thu báo lịch chứng kiến việc thí nghiệm cơ lý vật liệu thép - NOXH Yên Sở', weight: 0.15 },
        { title: 'Theo dõi báo lịch chứng kiến việc thí nghiệm cơ lý vật liệu ống thép sonic - NOXH Yên Sở', weight: 0.10 },
        { title: 'Theo dõi tiến độ công tác thí nghiệm Nhà thầu thí nghiệm O-Cell - NOXH Yên Sở', weight: 0.15 },
        { title: 'Bóc khối lượng phần tường vây; kiến trúc phần ngầm khu nhà ở xã hội C3-ODK3 & C3-ODK4 Yên Sở', weight: 0.24 },
        { title: 'Thực hiện lập Báo cáo ngày, tuần (hỗ trợ Ban CH công trường Dự Án NOXH Yên Sở)', weight: 0.05 },
        { title: 'Lập biện pháp thi công phần hoàn thiện hạng mục Trát CHC1', weight: 0.19 },
      ],
      qty: [0.82, 0.90, 0.79, 1, 1, 0.80, 1],
      qual: [0.82, 0.90, 0.83, 1, 1, 0.80, 1],
      timePlan: 100,
      time: [82, 90, 83, 87, 87, 80, 93.5],
      rulePlan: 30,
      rule: [30, 30, 30, 'tốt'],
      coopActual: 0.9,
    },
  };
  const evaluations = {};
  emps.forEach((emp) => {
    const sc = cfgByEmp[emp.id];
    const tasks = sc.customTasks || emp.kpiTasks || [];
    const getW = (i, defW) => (Array.isArray(sc.weights) ? sc.weights[i] : defW);
    const rPlan = sc.rulePlan || sc.timePlan;
    evaluations[emp.id] = {
      qtyRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qty[i] })),
      qualRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qual[i] })),
      timeRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: sc.timePlan, actual: sc.time[i] })),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: rPlan, actual: sc.rule[0] },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: rPlan, actual: sc.rule[1] },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: rPlan, actual: sc.rule[2] },
        { title: 'Thái độ làm việc', weight: 0.25, unit: 'Tháng', plan: 'tốt', actual: sc.rule[3] },
      ],
      coopRow: sc.coopActual !== undefined
        ? { weight: 1, unit: 'Tháng', plan: 1, actual: sc.coopActual }
        : { weight: 1, unit: 'Tháng', plan: 'tốt', actual: 'tốt' },
    };
  });
  return {
    month: '2026-09',
    evalDate: '2026-09-30',
    evaluations,
  };
}

function buildAug2026EmployeesSeed() {
  return buildDefaultEmployees().slice(0, 5);
}

function buildAug2026AttendanceSeed() {
  const ym = '2026-08';
  const daysCount = 31;
  const empIds = ['EMP-02', 'EMP-03', 'EMP-04', 'EMP-05'];
  const records = {};
  empIds.forEach((empId) => {
    const workDays = {};
    const mealDays = {};
    for (let d = 1; d <= daysCount; d++) {
      const k = pad2(d);
      const { isSunday } = getDayOfWeekLabel(ym, d);
      workDays[k] = isSunday ? '' : 'x';
      mealDays[k] = 'x';
    }
    records[empId] = { workDays, mealDays };
  });
  return {
    month: ym,
    mealPrice: 50000,
    records,
    leaveForms: [],
    updatedAt: '2026-08-31T10:00:00.000Z',
  };
}

function buildAug2026MonthlyKpiSeed() {
  const emps = buildAug2026EmployeesSeed();
  const cfgByEmp = {
    'EMP-01': { qty: [0.91, 0.93, 0.93, 0.90], qual: [0.92, 0.92, 0.91, 0.91], timePlan: 31, time: [30, 31, 30, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-02': { qty: [0.91, 0.92, 0.91, 0.91], qual: [0.92, 0.93, 0.92, 0.90], timePlan: 31, time: [29, 30, 30, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-03': {
      customTasks: [
        { title: 'Kiểm tra ký duyệt hồ sơ khối lượng, hồ sơ thanh toán tháng, theo dõi thanh toán với nhà thầu và với CĐT', weight: 0.90 },
        { title: 'Các công việc khác theo phân công từ Chỉ huy trưởng', weight: 0.10 },
      ],
      qty: [0.91, 0.92],
      qual: [0.93, 0.90],
      timePlan: 31,
      time: [30, 29],
      rule: [31, 31, 31, 'tốt'],
    },
    'EMP-04': { qty: [0.92, 0.93, 0.92, 0.92], qual: [0.92, 0.91, 0.91, 0.90], timePlan: 31, time: [30, 29, 29, 30], rule: [31, 31, 31, 'tốt'] },
    'EMP-05': { weights: [0.20, 0.55, 0.20, 0.05], qty: [0.91, 0.93, 0.90, 0.91], qual: [0.90, 0.91, 0.92, 0.93], timePlan: 31, time: [30, 29, 30, 29], rule: [31, 31, 31, 'tốt'] },
  };
  const evaluations = {};
  emps.forEach((emp) => {
    const sc = cfgByEmp[emp.id];
    const tasks = sc.customTasks || emp.kpiTasks || [];
    const getW = (i, defW) => (Array.isArray(sc.weights) ? sc.weights[i] : defW);
    evaluations[emp.id] = {
      qtyRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qty[i] })),
      qualRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: 1, actual: sc.qual[i] })),
      timeRows: tasks.map((t, i) => ({ title: t.title, weight: getW(i, t.weight), plan: sc.timePlan, actual: sc.time[i] })),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[0] },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[1] },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[2] },
        { title: 'Thái độ làm việc', weight: 0.25, unit: 'Tháng', plan: 'tốt', actual: sc.rule[3] },
      ],
      coopRow: { weight: 1, unit: 'Tháng', plan: 'tốt', actual: 'tốt' },
    };
  });
  return {
    month: '2026-08',
    evalDate: '2026-08-31',
    evaluations,
  };
}

function buildJul2026EmployeesSeed() {
  const base = buildDefaultEmployees();
  const thao = {
    ...base[0],
    bankAccount: '8824006175',
    bankName: 'BIDV',
    includeAttendance: true, // Tháng 7 có chấm công & ăn ca cho Nguyễn Hiếu Thảo
  };
  const minh = { ...base[1] };
  const hieu = { ...base[2] };
  const thanh = { ...base[3] };
  const baseFieldTasks = base[3].kpiTasks.map((t) => ({ ...t }));
  const duc = {
    id: 'EMP-11',
    name: 'Nguyễn Xuân Dực',
    role: 'Kỹ sư trắc đạc',
    bankAccount: '8833829003',
    bankName: 'BIDV',
    includeAttendance: true,
    active: true,
    kpiTasks: [
      { title: 'Kiểm tra, định vị tim, mốc tọa độ, cao độ', weight: 0.2 },
      { title: 'Kiểm tra định vị hệ tim trục ván khuôn dầm sàn, cột vách.', weight: 0.2 },
      { title: 'Kiểm tra cao độ ván khuôn và cao độ bê tông sau khi đổ bê tông', weight: 0.2 },
      { title: 'Kiểm tra nghiệm thu các công tác thi công khác trên công trường', weight: 0.2 },
      { title: 'Các công việc khác theo phân công từ Chỉ Huy Trưởng', weight: 0.2 },
    ],
  };
  const cuong = {
    id: 'EMP-12',
    name: 'Lê Xuân Cường',
    role: 'Kỹ sư hiện trường',
    bankAccount: '8833839560',
    bankName: 'BIDV',
    includeAttendance: true,
    active: true,
    kpiTasks: baseFieldTasks,
  };
  return [thao, minh, hieu, thanh, duc, cuong];
}

function buildJul2026AttendanceSeed() {
  const ym = '2026-07';
  const daysCount = 31;
  const empIds = ['EMP-01', 'EMP-02', 'EMP-03', 'EMP-04', 'EMP-11', 'EMP-12'];
  const records = {};
  empIds.forEach((empId) => {
    const workDays = {};
    const mealDays = {};
    for (let d = 1; d <= daysCount; d++) {
      const k = pad2(d);
      const { isSunday } = getDayOfWeekLabel(ym, d);
      if (empId !== 'EMP-01' && (d === 17 || d === 18)) {
        // 17/07 & 18/07 nghỉ hè cùng công ty (NH)
        workDays[k] = 'NH';
        mealDays[k] = 'NH';
      } else {
        workDays[k] = isSunday ? '' : 'x';
        mealDays[k] = 'x';
      }
    }
    records[empId] = { workDays, mealDays };
  });
  return {
    month: ym,
    mealPrice: 35000, // Tháng 7/2026 đơn giá ăn ca là 35.000đ/ngày
    records,
    leaveForms: [],
    updatedAt: '2026-07-31T10:00:00.000Z',
  };
}

function buildJul2026MonthlyKpiSeed() {
  const emps = buildJul2026EmployeesSeed();
  const cfgByEmp = {
    'EMP-01': { qty: [0.93, 0.91, 0.90, 0.91], qual: [0.93, 0.92, 0.91, 0.92], timePlan: 31, time: [30, 30, 30, 30], rule: [31, 31, 31, 'Tốt'] },
    'EMP-02': { qty: [1.00, 0.90, 0.80, 1.00], qual: [0.95, 0.90, 0.80, 1.00], timePlan: 31, time: [27, 27, 27, 27], rule: [31, 31, 31, 'Tốt'] },
    'EMP-03': {
      customTasks: [
        { title: 'Kiểm tra ký duyệt hồ sơ khối lượng, hồ sơ thanh toán tháng, theo dõi thanh toán với nhà thầu và với CĐT', weight: 0.90 },
        { title: 'Các công việc khác theo phân công từ Chỉ Huy Trưởng', weight: 0.10 },
      ],
      qty: [0.90, 0.80],
      qual: [0.95, 0.90],
      timePlan: 31,
      time: [30, 30],
      rule: [31, 31, 31, 'Tốt'],
    },
    'EMP-04': { qty: [1.00, 0.90, 0.80, 1.00], qual: [0.95, 0.90, 0.80, 1.00], timePlan: 31, time: [27, 27, 14, 27], rule: [31, 31, 31, 'Tốt'] },
    'EMP-11': { qty: [0.95, 0.90, 0.90, 0.90, 0.90], qual: [0.95, 0.90, 0.90, 0.90, 0.90], timePlan: 31, time: [28, 28, 28, 28, 28], rule: [31, 31, 31, 'Tốt'] },
    'EMP-12': { qty: [1.00, 0.90, 0.80, 1.00], qual: [1.00, 0.90, 0.80, 1.00], timePlan: 31, time: [28, 28, 14, 26], rule: [31, 31, 31, 'Tốt'] },
  };
  const evaluations = {};
  emps.forEach((emp) => {
    const sc = cfgByEmp[emp.id];
    const tasks = sc.customTasks || emp.kpiTasks || [];
    evaluations[emp.id] = {
      qtyRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: 1, actual: sc.qty[i] })),
      qualRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: 1, actual: sc.qual[i] })),
      timeRows: tasks.map((t, i) => ({ title: t.title, weight: t.weight, plan: sc.timePlan, actual: sc.time[i] })),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[0] },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[1] },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: sc.timePlan, actual: sc.rule[2] },
        { title: 'Thái độ làm việc', weight: 0.25, unit: 'Tháng', plan: 'Tốt', actual: sc.rule[3] },
      ],
      coopRow: { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' },
    };
  });
  return {
    month: '2026-07',
    evalDate: '2026-08-02',
    evaluations,
  };
}

export class OfficeManager {
  constructor() {
    this.isInitialized = false;
    this.currentTab = 'attendance'; // attendance | kpi-week | kpi-month | setup
    this.attMode = 'work'; // work | meal
    this.selectedMonth = currentMonthIso();
    this.selectedKpiMonth = currentMonthIso();
    this.selectedSetupEmpMonth = currentMonthIso();
    this.selectedWeekId = '';
    this.selectedKpiEmpId = 'EMP-01';
    this.activeAttCode = 'x';
    this.editingAttendanceMonth = null;
    this.editingKpiMonth = null;
    this.data = null;
    this._autoSyncTimer = null;
  }

  renderMonthPickerHtml(pickerId, ym, savedKeys = []) {
    const [yStr, mStr] = String(ym || currentMonthIso()).split('-');
    const savedSet = new Set(savedKeys || []);
    const months = Array.from({ length: 12 }, (_, i) => i + 1);
    return `
      <div class="maio-month-picker" id="${pickerId}" data-ym="${ym}" data-view-year="${yStr}" style="position: relative; display: inline-block;">
        <button type="button" class="button button-outline button-sm mp-trigger" style="min-width: 142px; justify-content: space-between; font-weight: 700; background: var(--bg-card);">
          <span><i class="fa-regular fa-calendar" style="color: var(--primary); margin-right: 5px;"></i>Tháng ${mStr}/${yStr}</span>
          <i class="fa-solid fa-chevron-down" style="font-size: 0.68rem; color: var(--text-muted); margin-left: 6px;"></i>
        </button>
        <div class="mp-popover" style="display: none; position: absolute; top: calc(100% + 4px); left: 0; z-index: 1200; width: 236px; background: var(--bg-card); border: 1px solid var(--border-color); border-radius: 10px; box-shadow: 0 12px 28px rgba(15,23,42,0.18); padding: 10px;">
          <div style="display: flex; align-items: center; justify-content: space-between; margin-bottom: 8px; padding-bottom: 6px; border-bottom: 1px solid var(--border-color);">
            <button type="button" class="button button-outline button-sm mp-prev-year" title="Năm trước" style="padding: 3px 9px;"><i class="fa-solid fa-chevron-left"></i></button>
            <strong class="mp-year-label" style="font-size: 0.94rem; color: var(--text-main);">${yStr}</strong>
            <button type="button" class="button button-outline button-sm mp-next-year" title="Năm sau" style="padding: 3px 9px;"><i class="fa-solid fa-chevron-right"></i></button>
          </div>
          <div class="mp-grid" style="display: grid; grid-template-columns: repeat(4, 1fr); gap: 5px;">
            ${months.map((m) => {
              const mm = pad2(m);
              const key = `${yStr}-${mm}`;
              const isActive = key === ym;
              const hasData = savedSet.has(key);
              return `
                <button type="button" class="mp-month-btn" data-mp-month="${mm}" style="position:relative; padding: 6px 2px; border-radius: 6px; border: 1px solid ${isActive ? 'var(--primary)' : 'var(--border-color)'}; background: ${isActive ? 'var(--primary)' : 'var(--bg-main)'}; color: ${isActive ? '#fff' : 'var(--text-main)'}; font-size: 0.78rem; font-weight: ${isActive ? '700' : '600'}; cursor: pointer;">
                  Th ${m}
                  ${hasData && !isActive ? '<span style="position:absolute; top:2px; right:3px; width:5px; height:5px; border-radius:50%; background:#16a34a;"></span>' : ''}
                </button>
              `;
            }).join('')}
          </div>
          <div style="display:flex; justify-content: flex-end; margin-top: 8px; padding-top: 6px; border-top: 1px solid var(--border-color);">
            <button type="button" class="mp-this-month" style="background:none; border:none; color:var(--primary); font-size:0.76rem; font-weight:700; cursor:pointer;">Tháng hiện tại</button>
          </div>
        </div>
      </div>
    `;
  }

  bindMonthPickerEvents(container, pickerId, savedKeys, onSelect) {
    const rootEl = container.querySelector(`#${pickerId}`);
    if (!rootEl) return;
    const trigger = rootEl.querySelector('.mp-trigger');
    const popover = rootEl.querySelector('.mp-popover');
    const yearLabel = rootEl.querySelector('.mp-year-label');
    const savedSet = new Set(savedKeys || []);
    const activeYm = rootEl.getAttribute('data-ym') || currentMonthIso();
    let viewYear = Number(rootEl.getAttribute('data-view-year') || activeYm.split('-')[0]);

    const refreshGrid = () => {
      if (yearLabel) yearLabel.textContent = String(viewYear);
      rootEl.querySelectorAll('.mp-month-btn').forEach((btn) => {
        const mm = btn.getAttribute('data-mp-month');
        const key = `${viewYear}-${mm}`;
        const isActive = key === activeYm;
        const hasData = savedSet.has(key);
        btn.style.borderColor = isActive ? 'var(--primary)' : 'var(--border-color)';
        btn.style.background = isActive ? 'var(--primary)' : 'var(--bg-main)';
        btn.style.color = isActive ? '#fff' : 'var(--text-main)';
        btn.style.fontWeight = isActive ? '700' : '600';
        const oldDot = btn.querySelector('span');
        if (oldDot) oldDot.remove();
        if (hasData && !isActive) {
          btn.insertAdjacentHTML('beforeend', '<span style="position:absolute; top:2px; right:3px; width:5px; height:5px; border-radius:50%; background:#16a34a;"></span>');
        }
      });
    };

    trigger?.addEventListener('click', (e) => {
      e.stopPropagation();
      const isOpen = popover.style.display === 'block';
      document.querySelectorAll('.mp-popover').forEach((p) => { p.style.display = 'none'; });
      popover.style.display = isOpen ? 'none' : 'block';
    });

    popover?.addEventListener('click', (e) => e.stopPropagation());

    rootEl.querySelector('.mp-prev-year')?.addEventListener('click', () => {
      viewYear -= 1;
      refreshGrid();
    });

    rootEl.querySelector('.mp-next-year')?.addEventListener('click', () => {
      viewYear += 1;
      refreshGrid();
    });

    rootEl.querySelectorAll('.mp-month-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        const mm = btn.getAttribute('data-mp-month');
        popover.style.display = 'none';
        onSelect(`${viewYear}-${mm}`);
      });
    });

    rootEl.querySelector('.mp-this-month')?.addEventListener('click', () => {
      popover.style.display = 'none';
      onSelect(currentMonthIso());
    });

    const onDocClick = (e) => {
      if (!document.body.contains(rootEl)) {
        document.removeEventListener('click', onDocClick);
        return;
      }
      if (!rootEl.contains(e.target)) {
        popover.style.display = 'none';
      }
    };
    document.addEventListener('click', onDocClick);
  }

  getStorageKeys() {
    const email = (gdrive?.currentUser?.email || 'local').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return {
      data: `maio_office_data_${email}`,
      pendingSync: `maio_office_pending_sync_${email}`,
    };
  }

  createDefaultData() {
    return {
      updatedAt: '',
      settings: {
        companyName: 'CÔNG TY CỔ PHẦN ĐẦU TƯ XÂY DỰNG VÀ KỸ THUẬT VNCN E&C',
        projectName: 'Ban ĐHDA Westlake Residential',
        location: 'Khu D6, phường Tây Hồ, Hà Nội',
        mealPrice: 50000,
        mealNote: 'Không có bếp ăn',
        signers: {
          preparerRole: 'Người chấm công',
          preparerName: 'Mai Văn Hiếu',
          preparerSig: '',
          directorRole: 'Trưởng BĐH Dự Án',
          directorName: 'Nguyễn Hiếu Thảo',
          directorSig: '',
          hrRole: 'Phòng Nhân sự & QHCC',
          hrName: 'Đoàn Thu Thủy',
          hrSig: '',
          deptHeadRole: 'Trưởng ban Đầu tư và Quản lý dự án',
          deptHeadName: 'Trịnh Thái Toàn',
          deptHeadSig: '',
        },
        kpiGradingScale: DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g })),
        kpiEvalConfig: { ...DEFAULT_KPI_EVAL_CONFIG },
      },
      employees: buildDefaultEmployees(),
      employeesByMonth: {
        '2026-07': buildJul2026EmployeesSeed(),
        '2026-08': buildAug2026EmployeesSeed(),
        '2026-09': buildSep2026EmployeesSeed(),
        '2026-10': buildDefaultEmployees(),
        '2026-11': buildDefaultEmployees(),
      },
      attendanceByMonth: {
        '2026-07': buildJul2026AttendanceSeed(),
        '2026-08': buildAug2026AttendanceSeed(),
        '2026-09': buildSep2026AttendanceSeed(),
        '2026-10': buildOct2026AttendanceSeed(),
        '2026-11': buildNov2026AttendanceSeed(),
      },
      weeklyKpis: [],
      monthlyKpis: {
        '2026-07': buildJul2026MonthlyKpiSeed(),
        '2026-08': buildAug2026MonthlyKpiSeed(),
        '2026-09': buildSep2026MonthlyKpiSeed(),
        '2026-10': buildOct2026MonthlyKpiSeed(),
        '2026-11': buildNov2026MonthlyKpiSeed(),
      },
      jul2026SeedApplied: true,
      aug2026SeedApplied: true,
      sep2026SeedApplied: true,
      oct2026SeedApplied: true,
      nov2026SeedApplied: true,
      dec2026CleanupApplied: true,
      empSignatures: {},
    };
  }

  normalizeData(raw) {
    const def = this.createDefaultData();
    if (!raw || typeof raw !== 'object') return def;
    return {
      updatedAt: raw.updatedAt || '',
      settings: {
        ...def.settings,
        ...(raw.settings || {}),
        signers: {
          ...def.settings.signers,
          ...(raw.settings?.signers || {}),
        },
        kpiGradingScale: Array.isArray(raw.settings?.kpiGradingScale) && raw.settings.kpiGradingScale.length > 0
          ? raw.settings.kpiGradingScale.map((g) => ({ ...g }))
          : DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g })),
        kpiEvalConfig: {
          ...DEFAULT_KPI_EVAL_CONFIG,
          ...(raw.settings?.kpiEvalConfig || {}),
        },
      },
      employees: Array.isArray(raw.employees) && raw.employees.length > 0 ? raw.employees : def.employees,
      employeesByMonth: raw.employeesByMonth && typeof raw.employeesByMonth === 'object' ? raw.employeesByMonth : {},
      attendanceByMonth: raw.attendanceByMonth && typeof raw.attendanceByMonth === 'object' ? raw.attendanceByMonth : {},
      weeklyKpis: Array.isArray(raw.weeklyKpis) ? raw.weeklyKpis : [],
      monthlyKpis: raw.monthlyKpis && typeof raw.monthlyKpis === 'object' ? raw.monthlyKpis : {},
      jul2026SeedApplied: Boolean(raw.jul2026SeedApplied),
      aug2026SeedApplied: Boolean(raw.aug2026SeedApplied),
      sep2026SeedApplied: Boolean(raw.sep2026SeedApplied),
      oct2026SeedApplied: Boolean(raw.oct2026SeedApplied),
      nov2026SeedApplied: Boolean(raw.nov2026SeedApplied),
      dec2026CleanupApplied: Boolean(raw.dec2026CleanupApplied),
      empSignatures: raw.empSignatures && typeof raw.empSignatures === 'object' ? raw.empSignatures : {},
    };
  }

  loadFromLocal() {
    const keys = this.getStorageKeys();
    try {
      const raw = localStorage.getItem(keys.data);
      this.data = raw ? this.normalizeData(JSON.parse(raw)) : this.createDefaultData();
    } catch (_) {
      this.data = this.createDefaultData();
    }
    this.ensureNov2026Seed();
  }

  ensureNov2026Seed() {
    if (!this.data) return;
    let changed = false;
    if (!this.data.dec2026CleanupApplied) {
      if (this.data.attendanceByMonth['2026-12']) {
        delete this.data.attendanceByMonth['2026-12'];
      }
      this.data.dec2026CleanupApplied = true;
      changed = true;
    }
    if (!this.data.jul2026SeedApplied) {
      this.data.employeesByMonth['2026-07'] = buildJul2026EmployeesSeed();
      const existingJulLeaves = Array.isArray(this.data.attendanceByMonth['2026-07']?.leaveForms)
        ? this.data.attendanceByMonth['2026-07'].leaveForms
        : [];
      const julAtt = buildJul2026AttendanceSeed();
      if (existingJulLeaves.length > 0) julAtt.leaveForms = existingJulLeaves;
      this.data.attendanceByMonth['2026-07'] = julAtt;
      this.data.monthlyKpis['2026-07'] = buildJul2026MonthlyKpiSeed();
      this.data.jul2026SeedApplied = true;
      changed = true;
    }
    if (!this.data.aug2026SeedApplied) {
      this.data.employeesByMonth['2026-08'] = buildAug2026EmployeesSeed();
      const existingAugLeaves = Array.isArray(this.data.attendanceByMonth['2026-08']?.leaveForms)
        ? this.data.attendanceByMonth['2026-08'].leaveForms
        : [];
      const augAtt = buildAug2026AttendanceSeed();
      if (existingAugLeaves.length > 0) augAtt.leaveForms = existingAugLeaves;
      this.data.attendanceByMonth['2026-08'] = augAtt;
      this.data.monthlyKpis['2026-08'] = buildAug2026MonthlyKpiSeed();
      this.data.aug2026SeedApplied = true;
      changed = true;
    }
    if (!this.data.sep2026SeedApplied) {
      this.data.employeesByMonth['2026-09'] = buildSep2026EmployeesSeed();
      const existingSepLeaves = Array.isArray(this.data.attendanceByMonth['2026-09']?.leaveForms)
        ? this.data.attendanceByMonth['2026-09'].leaveForms
        : [];
      const sepAtt = buildSep2026AttendanceSeed();
      if (existingSepLeaves.length > 0) sepAtt.leaveForms = existingSepLeaves;
      this.data.attendanceByMonth['2026-09'] = sepAtt;
      this.data.monthlyKpis['2026-09'] = buildSep2026MonthlyKpiSeed();
      this.data.sep2026SeedApplied = true;
      changed = true;
    }
    if (!this.data.oct2026SeedApplied) {
      if (!Array.isArray(this.data.employeesByMonth['2026-10']) || this.data.employeesByMonth['2026-10'].length === 0) {
        this.data.employeesByMonth['2026-10'] = buildDefaultEmployees();
      }
      const existingOctLeaves = Array.isArray(this.data.attendanceByMonth['2026-10']?.leaveForms)
        ? this.data.attendanceByMonth['2026-10'].leaveForms
        : [];
      const octAtt = buildOct2026AttendanceSeed();
      if (existingOctLeaves.length > 0) octAtt.leaveForms = existingOctLeaves;
      this.data.attendanceByMonth['2026-10'] = octAtt;
      this.data.monthlyKpis['2026-10'] = buildOct2026MonthlyKpiSeed();
      this.data.oct2026SeedApplied = true;
      changed = true;
    }
    if (!this.data.nov2026SeedApplied) {
      if (!Array.isArray(this.data.employeesByMonth['2026-11']) || this.data.employeesByMonth['2026-11'].length === 0) {
        this.data.employeesByMonth['2026-11'] = buildDefaultEmployees();
      }
      const existingLeaves = Array.isArray(this.data.attendanceByMonth['2026-11']?.leaveForms)
        ? this.data.attendanceByMonth['2026-11'].leaveForms
        : [];
      const novAtt = buildNov2026AttendanceSeed();
      if (existingLeaves.length > 0) {
        novAtt.leaveForms = existingLeaves;
      }
      this.data.attendanceByMonth['2026-11'] = novAtt;
      this.data.monthlyKpis['2026-11'] = buildNov2026MonthlyKpiSeed();
      this.data.nov2026SeedApplied = true;
      changed = true;
    } else {
      if (!this.data.employeesByMonth['2026-11']) {
        this.data.employeesByMonth['2026-11'] = buildDefaultEmployees();
        changed = true;
      }
      if (!this.data.attendanceByMonth['2026-11']) {
        this.data.attendanceByMonth['2026-11'] = buildNov2026AttendanceSeed();
        changed = true;
      }
      if (!this.data.monthlyKpis['2026-11']) {
        this.data.monthlyKpis['2026-11'] = buildNov2026MonthlyKpiSeed();
        changed = true;
      }
    }
    if (changed) {
      this.saveLocal(true);
    }
  }

  saveLocal(skipAutoSync = false) {
    if (!this.data) return;
    const keys = this.getStorageKeys();
    if (!skipAutoSync) {
      this.data.updatedAt = new Date().toISOString();
    }
    try {
      localStorage.setItem(keys.data, JSON.stringify(this.data));
      if (!skipAutoSync) localStorage.setItem(keys.pendingSync, '1');
    } catch (err) {
      console.warn('Office saveLocal error:', err);
    }
    if (!skipAutoSync) this.scheduleAutoDriveSync();
  }

  scheduleAutoDriveSync() {
    if (!gdrive || !gdrive.currentUser || gdrive.currentUser.isOffline) return;
    clearTimeout(this._autoSyncTimer);
    this._autoSyncTimer = setTimeout(() => {
      this.syncToDrive({ silent: true }).catch((e) => console.warn('Office auto sync warning:', e));
    }, 1500);
  }

  async syncToDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || gdrive.currentUser?.isOffline) return false;
    if (!gdrive.isSignedIn()) {
      const refreshed = await gdrive.trySilentRefreshToken();
      if (!refreshed || !gdrive.isSignedIn()) {
        if (!silent) this.showToast('Phiên Google Drive đã hết hạn — vui lòng đăng nhập lại để đồng bộ.', 'warning');
        return false;
      }
    }
    try {
      const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong']);
      const nowIso = new Date().toISOString();
      this.data.updatedAt = nowIso;
      await gdrive.saveJsonFile(
        'office_data.json',
        { schema: 'maio_office_v1', ...this.data },
        folderId
      );
      const keys = this.getStorageKeys();
      localStorage.setItem(keys.data, JSON.stringify(this.data));
      localStorage.removeItem(keys.pendingSync);
      if (!silent) this.showToast('Đã đồng bộ dữ liệu Văn phòng lên Drive!', 'success');
      return true;
    } catch (err) {
      console.warn('Office Drive sync error:', err);
      if (!silent) this.showToast(`Lỗi đồng bộ Drive: ${err.message}`, 'error');
      return false;
    }
  }

  async loadFromDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) return;
    try {
      const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong']);
      const files = await gdrive.listProjectFiles(folderId);
      const file = (files || []).find((f) => f.name === 'office_data.json');
      const keys = this.getStorageKeys();
      const hasPending = localStorage.getItem(keys.pendingSync) === '1';

      if (!file) {
        if (hasPending || (this.data && (Object.keys(this.data.attendanceByMonth || {}).length > 0 || (this.data.weeklyKpis || []).length > 0))) {
          await this.syncToDrive({ silent: true });
        }
        return;
      }

      const remoteJson = await gdrive.readJsonFile(file.id);
      if (remoteJson) {
        // Drive luôn là nguồn mới nhất khi đăng nhập -> ưu tiên tải từ Drive về Local
        this.data = this.normalizeData(remoteJson);
        this.ensureNov2026Seed();
        this.saveLocal(true);
        localStorage.removeItem(keys.pendingSync);
        if (this.isInitialized) this.render();
      }
      if (!silent) this.showToast('Đã tải dữ liệu Văn phòng từ Drive!', 'success');
    } catch (err) {
      console.warn('Office Drive load warning:', err);
    }
  }

  async init() {
    this.loadFromLocal();
    this.isInitialized = true;
    this.render();
    this.loadFromDrive({ silent: true }).catch(() => {});
  }

  showToast(msg, type = 'info') {
    if (typeof window.showToast === 'function') {
      window.showToast(msg, type);
      return;
    }
    const existing = document.getElementById('maio-office-toast');
    if (existing) existing.remove();
    const div = document.createElement('div');
    div.id = 'maio-office-toast';
    const bg = type === 'success' ? '#059669' : type === 'error' ? '#dc2626' : type === 'warning' ? '#d97706' : '#0284c7';
    div.style.cssText = `position:fixed;bottom:24px;right:24px;z-index:99999;background:${bg};color:#fff;padding:10px 16px;border-radius:8px;font-size:0.84rem;font-weight:600;box-shadow:0 8px 20px rgba(0,0,0,0.2);`;
    div.textContent = msg;
    document.body.appendChild(div);
    setTimeout(() => div.remove(), 3000);
  }

  // ==================== NHÂN SỰ THEO THÁNG ====================
  cloneEmployeesList(list) {
    return (list || []).map((e) => ({
      ...e,
      kpiTasks: Array.isArray(e.kpiTasks) ? e.kpiTasks.map((t) => ({ ...t })) : [],
    }));
  }

  getEmployeesForMonth(ym, { attendanceOnly = false, activeOnly = true } = {}) {
    const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
    let list = map[ym];
    if (!Array.isArray(list)) {
      // Tìm tháng gần nhất trước đó để kế thừa nhân sự nếu tháng mới chưa cấu hình riêng
      const prevKeys = Object.keys(map).filter((k) => k < ym && Array.isArray(map[k]) && map[k].length > 0).sort();
      const sourceList = prevKeys.length > 0 ? map[prevKeys[prevKeys.length - 1]] : (this.data.employees || []);
      list = this.cloneEmployeesList(sourceList);
    }
    return list.filter((e) => {
      if (activeOnly && e.active === false) return false;
      if (attendanceOnly && e.includeAttendance === false) return false;
      return true;
    });
  }

  ensureMonthEmployeesWritable(ym) {
    const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
    if (!Array.isArray(map[ym])) {
      map[ym] = this.cloneEmployeesList(this.getEmployeesForMonth(ym, { activeOnly: false }));
    }
    return map[ym];
  }

  // ==================== CHẤM CÔNG & ĂN CA ====================
  getOrCreateMonthAttendance(ym, opts = {}) {
    if (!this.data.attendanceByMonth[ym]) {
      const daysCount = getDaysInMonth(ym);
      const records = {};
      this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true }).forEach((emp) => {
        const workDays = {};
        const mealDays = {};
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          workDays[k] = isSunday ? '' : 'x';
          mealDays[k] = 'x';
        }
        records[emp.id] = { workDays, mealDays };
      });
      this.data.attendanceByMonth[ym] = {
        month: ym,
        mealPrice: Number(this.data.settings.mealPrice || 50000),
        records,
        leaveForms: [],
        status: opts.status || 'draft',
        updatedAt: new Date().toISOString(),
      };
      this.saveLocal();
    }
    return this.data.attendanceByMonth[ym];
  }

  calcWorkDaysTotal(daysObj = {}, daysCount = 30) {
    let total = 0;
    for (let d = 1; d <= daysCount; d++) {
      const code = String(daysObj[pad2(d)] || '').trim().toUpperCase();
      if (code === 'X' || code === 'NL' || code === 'P') total += 1;
      else if (code === '/') total += 0.5;
    }
    return total;
  }

  calcMealDaysTotal(daysObj = {}, daysCount = 30) {
    let total = 0;
    for (let d = 1; d <= daysCount; d++) {
      const code = String(daysObj[pad2(d)] || '').trim().toUpperCase();
      if (code === 'X') total += 1;
      else if (code === '/') total += 0.5;
    }
    return total;
  }

  // ==================== KPI CALCULATION ====================
  getDefaultKpiEvalForEmp(emp, periodUnit = 'Ngày', periodTarget = 7) {
    const tasks = Array.isArray(emp?.kpiTasks) && emp.kpiTasks.length > 0
      ? emp.kpiTasks
      : buildDefaultEmployees()[3].kpiTasks;

    const makeRows = (defaultVal) =>
      tasks.slice(0, 4).map((t, i) => ({
        title: t.title || `Công việc ${i + 1}`,
        weight: Number(t.weight ?? 0),
        plan: defaultVal,
        actual: defaultVal,
      }));

    return {
      outputPlan: 0,
      outputActual: 0,
      ipcPlan: 0,
      ipcActual: 0,
      qtyRows: makeRows(1),
      qualRows: makeRows(1),
      timeRows: makeRows(periodTarget),
      ruleRows: [
        { title: 'Đi làm đúng giờ', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Vệ sinh nơi làm việc đúng quy định', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Đồng phục đúng nội quy', weight: 0.25, unit: 'Ngày', plan: periodTarget, actual: periodTarget },
        { title: 'Thái độ làm việc', weight: 0.25, unit: periodUnit, plan: 'Tốt', actual: 'Tốt' },
      ],
      coopRow: { weight: 1, unit: periodUnit, plan: 'Tốt', actual: 'Tốt' },
    };
  }

  calcKpiRowRatio(plan, actual) {
    const pStr = String(plan ?? '').trim().toLowerCase();
    const aStr = String(actual ?? '').trim().toLowerCase();
    if (aStr === 'tốt' || aStr === 'tot') return 1;
    if (pStr === 'tốt' || pStr === 'tot') {
      const n = Number(actual);
      return Number.isFinite(n) && n > 0 ? Math.min(1.2, n) : 0;
    }
    const pNum = Number(plan);
    const aNum = Number(actual);
    if (!pNum || Number.isNaN(pNum) || Number.isNaN(aNum)) return 0;
    return Math.max(0, aNum / pNum);
  }

  getKpiGradingScale() {
    const raw = this.data?.settings?.kpiGradingScale;
    const list = Array.isArray(raw) && raw.length > 0 ? raw : DEFAULT_KPI_GRADING_SCALE;
    return [...list].sort((a, b) => Number(b.minScore || 0) - Number(a.minScore || 0));
  }

  getKpiEvalConfig() {
    return {
      ...DEFAULT_KPI_EVAL_CONFIG,
      ...(this.data?.settings?.kpiEvalConfig || {}),
    };
  }

  computeKpiScores(ev) {
    if (!ev) return { qtyScore: 0, qualScore: 0, timeScore: 0, ruleScore: 0, coopScore: 0, totalScore: 0 };
    const cfg = this.getKpiEvalConfig();
    const sumSection = (rows, maxPts) =>
      (rows || []).reduce((acc, r) => acc + maxPts * (Number(r.weight) || 0) * this.calcKpiRowRatio(r.plan, r.actual), 0);

    const qtyScore = sumSection(ev.qtyRows, Number(cfg.qtyMax) || 35);
    const qualScore = sumSection(ev.qualRows, Number(cfg.qualMax) || 35);
    const timeScore = sumSection(ev.timeRows, Number(cfg.timeMax) || 10);
    const ruleScore = sumSection(ev.ruleRows, Number(cfg.ruleMax) || 10);
    const coopScore = (Number(cfg.coopMax) || 10) * (Number(ev.coopRow?.weight) || 1) * this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
    const totalScore = qtyScore + qualScore + timeScore + ruleScore + coopScore;
    return { qtyScore, qualScore, timeScore, ruleScore, coopScore, totalScore };
  }

  getGradeFromScore(score, emp = null) {
    const cfg = this.getKpiEvalConfig();
    if (cfg.skipGradeForDirector && emp && (emp.id === 'EMP-01' || String(emp.role || '').toLowerCase().includes('trưởng ban'))) {
      return '';
    }
    const n = Math.round((Number(score) || 0) * 100) / 100;
    const scale = this.getKpiGradingScale();
    for (const item of scale) {
      if (n >= Number(item.minScore ?? 0)) return item.label;
    }
    return scale[scale.length - 1]?.label || 'D';
  }

  getGradeBadgeStyle(grade) {
    if (grade === 'AA') return 'background:#f3e8ff; color:#7e22ce; border:1px solid #d8b4fe; font-weight:800;';
    if (grade === 'A') return 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0; font-weight:700;';
    if (grade === 'B') return 'background:#dbeafe; color:#1d4ed8; border:1px solid #bfdbfe; font-weight:700;';
    if (grade === 'C') return 'background:#fef3c7; color:#b45309; border:1px solid #fde68a; font-weight:700;';
    if (grade === 'D') return 'background:#fee2e2; color:#b91c1c; border:1px solid #fecaca; font-weight:700;';
    return '';
  }

  buildExcelGradeFormula(colLetter, rowIdx) {
    const scale = this.getKpiGradingScale();
    if (scale.length === 0) return '""';
    let expr = `"${scale[scale.length - 1].label}"`;
    for (let i = scale.length - 2; i >= 0; i--) {
      const item = scale[i];
      expr = `IF(${colLetter}${rowIdx}>=${Number(item.minScore || 0)},"${item.label}",${expr})`;
    }
    return expr;
  }

  // ==================== RENDER CHÍNH ====================
  render() {
    const root = document.getElementById('office-module-root');
    if (!root) return;
    if (!this.data) this.loadFromLocal();

    root.innerHTML = `
      <div class="office-shell">
        <div class="office-topbar">
          <div class="office-tabs">
            <button type="button" class="office-tab-btn ${this.currentTab === 'attendance' ? 'active' : ''}" data-otab="attendance">
              <i class="fa-solid fa-calendar-check"></i> 01. Chấm công & Ăn ca
            </button>
            <button type="button" class="office-tab-btn ${this.currentTab === 'kpi-week' ? 'active' : ''}" data-otab="kpi-week">
              <i class="fa-solid fa-chart-line"></i> 02. KPI Tuần
            </button>
            <button type="button" class="office-tab-btn ${this.currentTab === 'kpi-month' ? 'active' : ''}" data-otab="kpi-month">
              <i class="fa-solid fa-award"></i> 03. KPI Tháng
            </button>
            <button type="button" class="office-tab-btn ${this.currentTab === 'setup' ? 'active' : ''}" data-otab="setup">
              <i class="fa-solid fa-sliders"></i> 04. Dữ liệu đầu vào & Chữ ký
            </button>
          </div>
          <div class="office-toolbar-group">
            <button type="button" id="btn-office-sync-drive" class="button button-outline button-sm" title="Đồng bộ dữ liệu Văn phòng lên Google Drive">
              <i class="fa-brands fa-google-drive" style="color: #2563eb;"></i> Đồng bộ Drive
            </button>
          </div>
        </div>

        <div id="office-tab-body"></div>
      </div>
    `;

    root.querySelectorAll('.office-tab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.currentTab = btn.getAttribute('data-otab') || 'attendance';
        this.render();
      });
    });

    root.querySelector('#btn-office-sync-drive')?.addEventListener('click', () => {
      this.syncToDrive({ silent: false });
    });

    const body = root.querySelector('#office-tab-body');
    if (this.currentTab === 'attendance') this.renderAttendanceTab(body);
    else if (this.currentTab === 'kpi-week') this.renderKpiWeekTab(body);
    else if (this.currentTab === 'kpi-month') this.renderKpiMonthTab(body);
    else if (this.currentTab === 'setup') this.renderSetupTab(body);
  }

  // ==================== TAB 1: CHẤM CÔNG & ĂN CA ====================
  renderAttendanceTab(container) {
    const ym = this.selectedMonth || currentMonthIso();
    const monthObj = this.data.attendanceByMonth?.[ym] || null;
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const allMonthKeys = Object.keys(this.data.attendanceByMonth || {}).sort().reverse();
    const savedMonths = allMonthKeys.filter((m) => this.data.attendanceByMonth[m]?.status !== 'draft');
    const draftMonths = allMonthKeys.filter((m) => this.data.attendanceByMonth[m]?.status === 'draft');
    const isDraft = monthObj?.status === 'draft';
    const isAttEditable = isDraft || this.editingAttendanceMonth === ym;
    const isMeal = this.attMode === 'meal';
    const mealPrice = Number(monthObj?.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const dayHeaders = [];
    for (let d = 1; d <= daysCount; d++) {
      dayHeaders.push({ d, key: pad2(d), ...getDayOfWeekLabel(ym, d) });
    }

    let grandMealDays = 0;
    let grandMealMoney = 0;

    container.innerHTML = `
      <div class="office-card">
        <div class="office-toolbar">
          <div class="office-toolbar-group">
            <label style="font-size: 0.82rem; font-weight: 600;">Tháng chấm:</label>
            ${this.renderMonthPickerHtml('att-month-picker', ym, allMonthKeys)}
            ${monthObj ? `
              <span style="display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:999px; font-size:0.74rem; font-weight:700; ${isDraft ? 'background:#fef3c7; color:#b45309; border:1px solid #fde68a;' : 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0;'}">
                <i class="fa-solid ${isDraft ? 'fa-pen-to-square' : 'fa-circle-check'}"></i>
                ${isDraft ? 'Bản nháp (chưa chốt)' : (isAttEditable ? 'Đang chỉnh sửa' : 'Đã lưu lịch sử')}
              </span>
              <div class="office-mode-pills">
                <button type="button" class="office-mode-pill ${!isMeal ? 'active' : ''}" data-att-mode="work">
                  <i class="fa-solid fa-user-check"></i> Bảng Chấm Công
                </button>
                <button type="button" class="office-mode-pill ${isMeal ? 'active' : ''}" data-att-mode="meal">
                  <i class="fa-solid fa-utensils"></i> Bảng Chấm Ăn Ca
                </button>
              </div>
            ` : ''}
          </div>

          ${monthObj ? `
            <div class="office-toolbar-group">
              <button type="button" id="btn-att-leave-forms" class="button button-outline button-sm" style="color: #7c3aed; border-color: #ddd6fe; background: #f5f3ff;" title="Quản lý & upload đơn xin nghỉ phép của nhân viên lên Drive">
                <i class="fa-solid fa-file-medical"></i> Đơn xin nghỉ phép (${Array.isArray(monthObj.leaveForms) ? monthObj.leaveForms.length : 0})
              </button>
              ${isAttEditable ? `
                <button type="button" id="btn-att-fill-defaults" class="button button-outline button-sm" title="Điền mặc định x cho các ngày làm việc trong tháng">
                  <i class="fa-solid fa-wand-magic-sparkles"></i> Điền mặc định
                </button>
                <button type="button" id="btn-att-sync-work-meal" class="button button-outline button-sm" title="Sao chép trạng thái nghỉ (P, N, /) từ Chấm công sang Ăn ca">
                  <i class="fa-solid fa-arrows-rotate"></i> Đồng bộ Công → Ăn ca
                </button>
                <button type="button" id="btn-att-save-history" class="button button-primary button-sm" style="background: ${isDraft ? '#2563eb' : '#0284c7'}; border-color: ${isDraft ? '#2563eb' : '#0284c7'};" title="Lưu & chốt bảng chấm công tháng ${monthStr}/${yearStr} vào lịch sử">
                  <i class="fa-solid fa-floppy-disk"></i> ${isDraft ? 'Lưu & Chốt lịch sử' : 'Lưu thay đổi'}
                </button>
              ` : `
                <button type="button" id="btn-att-edit-mode" class="button button-outline button-sm" style="color: #2563eb; border-color: #bfdbfe; background: #eff6ff;" title="Mở khóa để chỉnh sửa bảng chấm công tháng đã lưu">
                  <i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa
                </button>
              `}
              <select id="sel-att-export-scope" title="Chọn bảng muốn xuất Excel / PDF" style="padding: 4px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.78rem; font-weight: 600;">
                <option value="both" ${(this.attExportScope || 'both') === 'both' ? 'selected' : ''}>Xuất: Cả 2 bảng</option>
                <option value="work" ${this.attExportScope === 'work' ? 'selected' : ''}>Xuất: Chỉ Chấm Công</option>
                <option value="meal" ${this.attExportScope === 'meal' ? 'selected' : ''}>Xuất: Chỉ Ăn Ca</option>
              </select>
              <button type="button" id="btn-att-export-excel" class="button button-primary button-sm" style="background: #059669; border-color: #059669;">
                <i class="fa-solid fa-file-excel"></i> Xuất Excel
              </button>
              <button type="button" id="btn-att-export-pdf" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;" title="Xuất PDF chuẩn mẫu theo lựa chọn bảng">
                <i class="fa-solid fa-file-pdf"></i> Xuất PDF
              </button>
              <button type="button" id="btn-att-delete-month" class="button button-outline button-sm" style="color: #dc2626; border-color: #fecaca;" title="Xóa bảng chấm công tháng ${monthStr}/${yearStr}">
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          ` : ''}
        </div>

        ${savedMonths.length > 0 ? `
          <div class="office-history-pills">
            <span style="font-size: 0.76rem; color: #15803d; font-weight: 700;"><i class="fa-solid fa-box-archive"></i> Lịch sử đã lưu (${savedMonths.length}):</span>
            ${savedMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-hist-month="${m}">
                <i class="fa-solid fa-check" style="font-size: 0.68rem;"></i> Tháng ${m.split('-')[1]}/${m.split('-')[0]}
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${draftMonths.length > 0 ? `
          <div class="office-history-pills" style="margin-top: 6px;">
            <span style="font-size: 0.76rem; color: #b45309; font-weight: 700;"><i class="fa-solid fa-pen-ruler"></i> Bản nháp chưa chốt (${draftMonths.length}):</span>
            ${draftMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-hist-month="${m}" style="border-color: #fcd34d; background: ${m === ym ? '#d97706' : '#fffbeb'}; color: ${m === ym ? '#fff' : '#b45309'};">
                Tháng ${m.split('-')[1]}/${m.split('-')[0]} (Nháp)
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${!monthObj ? `
          <div style="margin-top: 18px; padding: 42px 24px; text-align: center; border: 2px dashed var(--border-color); border-radius: 14px; background: var(--bg-main);">
            <div style="font-size: 2.2rem; color: #94a3b8; margin-bottom: 10px;"><i class="fa-regular fa-calendar-plus"></i></div>
            <div style="font-size: 1rem; font-weight: 700; color: var(--text-main); margin-bottom: 6px;">
              Tháng ${monthStr}/${yearStr} chưa có bảng chấm công &amp; ăn ca
            </div>
            <div style="font-size: 0.84rem; color: var(--text-muted); margin-bottom: 18px;">
              Nhấn nút bên dưới để khởi tạo bảng chấm công mới cho tháng ${monthStr}/${yearStr} (${employees.length} nhân sự), sau đó chấm công và bấm <strong>Lưu &amp; Chốt lịch sử</strong> khi hoàn tất.
            </div>
            <button type="button" id="btn-att-create-month" class="button button-primary" style="padding: 9px 20px; font-weight: 700;">
              <i class="fa-solid fa-plus"></i> Tạo bảng chấm công tháng ${monthStr}/${yearStr}
            </button>
          </div>
        ` : `
          <div class="att-palette">
          <span style="font-size: 0.78rem; font-weight: 700; color: var(--text-secondary);">Chọn ký hiệu rồi bấm vào ô ngày:</span>
          ${ATT_CODES.map((c) => `
            <button type="button" class="att-code-chip ${this.activeAttCode === c.code ? 'active' : ''}" data-pick-code="${c.code}">
              <strong>${c.short}</strong> <span>${c.label.includes('—') ? c.label.split('—')[1].trim() : ''}</span>
            </button>
          `).join('')}
        </div>

        <div class="att-sheet-header">
          <div class="att-sheet-company">${escapeHtml(this.data.settings.companyName)}</div>
          <div class="att-sheet-project">${escapeHtml(this.data.settings.projectName)}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</div>
          <div class="att-sheet-title">${isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG'}</div>
          <div class="att-sheet-month">Tháng ${monthStr}/${yearStr}</div>
        </div>

        <div class="att-table-wrap">
          <table class="att-table">
            <thead>
              <tr>
                <th rowspan="3" class="sticky-col-1">TT</th>
                <th rowspan="3" class="sticky-col-2">Họ và tên</th>
                <th colspan="${daysCount}">Ngày trong tháng ${monthStr}/${yearStr}</th>
                ${isMeal ? `
                  <th rowspan="3">Ngày ở CT</th>
                  <th rowspan="3">Thành tiền</th>
                  <th rowspan="3">STK</th>
                  <th rowspan="3">Ngân hàng</th>
                ` : `
                  <th rowspan="3">Tổng số công</th>
                `}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="${h.isSunday ? 'is-sunday' : ''}">${h.label}</th>`).join('')}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="${h.isSunday ? 'is-sunday' : ''}">${h.key}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              ${employees.map((emp, idx) => {
                if (!monthObj.records[emp.id]) {
                  monthObj.records[emp.id] = { workDays: {}, mealDays: {} };
                }
                const rec = monthObj.records[emp.id];
                const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
                const totalDays = isMeal
                  ? this.calcMealDaysTotal(dayMap, daysCount)
                  : this.calcWorkDaysTotal(dayMap, daysCount);
                const money = totalDays * mealPrice;
                if (isMeal) {
                  grandMealDays += totalDays;
                  grandMealMoney += money;
                }
                return `
                  <tr>
                    <td class="sticky-col-1">${idx + 1}</td>
                    <td class="sticky-col-2">${escapeHtml(emp.name)}</td>
                    ${dayHeaders.map((h) => {
                      const rawVal = dayMap[h.key] ?? '';
                      const val = rawVal === 'X' ? 'x' : rawVal;
                      return `<td class="att-day-cell ${h.isSunday ? 'is-sunday' : ''}" data-emp-id="${emp.id}" data-day="${h.key}" data-code="${escapeHtml(val)}" title="${escapeHtml(emp.name)} — Ngày ${h.key}/${monthStr}">${escapeHtml(val)}</td>`;
                    }).join('')}
                    ${isMeal ? `
                      <td><strong>${totalDays}</strong></td>
                      <td style="text-align: right; padding: 4px 6px;"><strong>${Math.round(money).toLocaleString('vi-VN')}</strong></td>
                      <td>${escapeHtml(emp.bankAccount || '')}</td>
                      <td>${escapeHtml(emp.bankName || '')}</td>
                    ` : `
                      <td><strong>${totalDays}</strong></td>
                    `}
                  </tr>
                `;
              }).join('')}
              ${isMeal ? `
                <tr>
                  <td colspan="${2 + daysCount}" style="font-weight: 800; text-align: center;">Tổng số (a)</td>
                  <td><strong>${grandMealDays} (a)</strong></td>
                  <td style="text-align: right; padding: 4px 6px;"><strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')}</strong></td>
                  <td colspan="2"></td>
                </tr>
              ` : ''}
            </tbody>
          </table>
        </div>

        ${isMeal ? `
          <div style="margin-top: 10px; font-size: 0.8rem; color: var(--text-secondary); display: flex; flex-wrap: wrap; gap: 18px;">
            <div>- Tiền ăn ca cho các cán bộ/ nhân viên là: <strong>${mealPrice.toLocaleString('vi-VN')} đồng/người/ngày (b)</strong></div>
            <div>- Thành tiền (axb): <strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')} VNĐ</strong></div>
          </div>
        ` : ''}

        <div class="att-sign-grid">
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.preparerRole || 'Người chấm công')}</div>
            ${sig.preparerSig ? `<img src="${sig.preparerSig}" class="att-sign-img" alt="Chữ ký người lập">` : '<div style="height:54px; display:flex; align-items:center; color:var(--text-muted); font-size:0.75rem;">(Chưa tải ảnh chữ ký)</div>'}
            <div class="att-sign-name">${escapeHtml(sig.preparerName || '')}</div>
          </div>
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.directorRole || 'Trưởng BĐH Dự Án')}</div>
            ${sig.directorSig ? `<img src="${sig.directorSig}" class="att-sign-img" alt="Chữ ký trưởng BĐH">` : '<div style="height:54px; display:flex; align-items:center; color:var(--text-muted); font-size:0.75rem;">(Chưa tải ảnh chữ ký)</div>'}
            <div class="att-sign-name">${escapeHtml(sig.directorName || '')}</div>
          </div>
          <div class="att-sign-box">
            <div class="att-sign-role">${escapeHtml(sig.hrRole || 'Phòng Nhân sự & QHCC')}</div>
            ${sig.hrSig ? `<img src="${sig.hrSig}" class="att-sign-img" alt="Chữ ký NS">` : '<div style="height:54px;"></div>'}
            <div class="att-sign-name">${escapeHtml(sig.hrName || '')}</div>
          </div>
        </div>
        `}
      </div>
    `;

    this.bindMonthPickerEvents(container, 'att-month-picker', allMonthKeys, (newYm) => {
      this.selectedMonth = newYm;
      this.renderAttendanceTab(container);
    });

    container.querySelectorAll('[data-hist-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedMonth = btn.getAttribute('data-hist-month');
        this.renderAttendanceTab(container);
      });
    });

    container.querySelector('#btn-att-create-month')?.addEventListener('click', () => {
      this.getOrCreateMonthAttendance(ym, { status: 'draft' });
      this.renderAttendanceTab(container);
      this.showToast(`Đã tạo bảng chấm công nháp cho tháng ${monthStr}/${yearStr}. Nhớ bấm "Lưu & Chốt lịch sử" sau khi chấm xong!`, 'info');
    });

    if (!monthObj) return;

    container.querySelector('#btn-att-edit-mode')?.addEventListener('click', () => {
      this.editingAttendanceMonth = ym;
      this.renderAttendanceTab(container);
      this.showToast(`Đã mở khóa chỉnh sửa bảng chấm công tháng ${monthStr}/${yearStr}. Bấm "Lưu thay đổi" khi xong!`, 'info');
    });

    container.querySelectorAll('[data-att-mode]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.attMode = btn.getAttribute('data-att-mode') || 'work';
        this.renderAttendanceTab(container);
      });
    });

    container.querySelectorAll('[data-pick-code]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.activeAttCode = btn.getAttribute('data-pick-code') ?? '';
        container.querySelectorAll('[data-pick-code]').forEach((b) => b.classList.remove('active'));
        btn.classList.add('active');
      });
    });

    container.querySelectorAll('.att-day-cell').forEach((cell) => {
      cell.addEventListener('click', () => {
        if (!isAttEditable) {
          this.showToast('Tháng này đã lưu lịch sử. Hãy bấm nút "Chỉnh sửa" ở trên để sửa đổi!', 'warning');
          return;
        }
        const empId = cell.getAttribute('data-emp-id');
        const dayKey = cell.getAttribute('data-day');
        if (!empId || !dayKey) return;
        const rec = monthObj.records[empId] || (monthObj.records[empId] = { workDays: {}, mealDays: {} });
        const targetMap = isMeal ? (rec.mealDays || (rec.mealDays = {})) : (rec.workDays || (rec.workDays = {}));
        targetMap[dayKey] = this.activeAttCode;
        monthObj.updatedAt = new Date().toISOString();
        this.saveLocal();
        this.renderAttendanceTab(container);
      });
    });

    container.querySelector('#btn-att-fill-defaults')?.addEventListener('click', () => {
      employees.forEach((emp) => {
        const rec = monthObj.records[emp.id] || (monthObj.records[emp.id] = { workDays: {}, mealDays: {} });
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          if (isMeal) rec.mealDays[k] = 'x';
          else rec.workDays[k] = isSunday ? '' : 'x';
        }
      });
      monthObj.updatedAt = new Date().toISOString();
      this.saveLocal();
      this.renderAttendanceTab(container);
      this.showToast(`Đã điền mặc định cho tháng ${monthStr}/${yearStr}`, 'success');
    });

    container.querySelector('#btn-att-sync-work-meal')?.addEventListener('click', () => {
      employees.forEach((emp) => {
        const rec = monthObj.records[emp.id] || (monthObj.records[emp.id] = { workDays: {}, mealDays: {} });
        for (let d = 1; d <= daysCount; d++) {
          const k = pad2(d);
          const { isSunday } = getDayOfWeekLabel(ym, d);
          const wRaw = String(rec.workDays[k] || '').trim();
          const w = wRaw.toUpperCase();
          if (isSunday) {
            rec.mealDays[k] = w === 'X' ? 'x' : (wRaw || 'x');
          } else {
            rec.mealDays[k] = w === 'P' || w === 'N' || w === 'NL' || w === 'NH' ? w : (w === 'X' || !wRaw ? 'x' : wRaw);
          }
        }
      });
      monthObj.updatedAt = new Date().toISOString();
      this.saveLocal();
      this.renderAttendanceTab(container);
      this.showToast('Đã đồng bộ ký hiệu từ Bảng Chấm Công sang Bảng Ăn Ca!', 'success');
    });

    container.querySelector('#btn-att-leave-forms')?.addEventListener('click', () => {
      this.openLeaveFormsModal(ym, container);
    });

    container.querySelector('#btn-att-save-history')?.addEventListener('click', () => {
      monthObj.status = 'saved';
      monthObj.savedAt = new Date().toISOString();
      monthObj.updatedAt = new Date().toISOString();
      if (this.editingAttendanceMonth === ym) this.editingAttendanceMonth = null;
      this.saveLocal(false);
      this.renderAttendanceTab(container);
      this.showToast(`Đã lưu & chốt bảng chấm công tháng ${monthStr}/${yearStr} vào lịch sử!`, 'success');
    });

    container.querySelector('#sel-att-export-scope')?.addEventListener('change', (e) => {
      this.attExportScope = e.target.value || 'both';
    });

    container.querySelector('#btn-att-export-excel')?.addEventListener('click', () => {
      const scope = container.querySelector('#sel-att-export-scope')?.value || this.attExportScope || 'both';
      this.exportAttendanceExcel(ym, scope);
    });

    container.querySelector('#btn-att-export-pdf')?.addEventListener('click', () => {
      const scope = container.querySelector('#sel-att-export-scope')?.value || this.attExportScope || 'both';
      this.exportAttendancePdf(ym, scope);
    });

    container.querySelector('#btn-att-delete-month')?.addEventListener('click', () => {
      if (!confirm(`Xóa bảng chấm công tháng ${monthStr}/${yearStr}?`)) return;
      delete this.data.attendanceByMonth[ym];
      this.saveLocal(false);
      this.renderAttendanceTab(container);
      this.showToast(`Đã xóa bảng chấm công tháng ${monthStr}/${yearStr}.`, 'info');
    });
  }

  openLeaveFormsModal(ym, tabContainer) {
    const monthObj = this.getOrCreateMonthAttendance(ym);
    if (!Array.isArray(monthObj.leaveForms)) monthObj.leaveForms = [];
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });

    document.getElementById('off-leave-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'off-leave-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 94vw; max-height: 88vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <div>
            <h3 style="margin: 0; font-size: 1rem;"><i class="fa-solid fa-file-medical" style="color: #7c3aed;"></i> Đơn xin nghỉ phép — Tháng ${monthStr}/${yearStr}</h3>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">Upload ảnh/PDF đơn xin nghỉ phép lên Drive (<code>MAIO_Data/02_QuanLy_VanPhong/DonXinNghiPhep/${ym}</code>)</div>
          </div>
          <button type="button" class="btn-close-leave-modal" style="background: none; border: none; font-size: 1.4rem; cursor: pointer;">&times;</button>
        </div>

        <div class="modal-body" style="padding: 14px 18px; overflow-y: auto; display: flex; flex-direction: column; gap: 12px;">
          <form id="form-off-add-leave" style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 10px; padding: 12px; display: flex; flex-direction: column; gap: 10px;">
            <div class="office-grid-3">
              <div class="office-field-group">
                <label>Nhân viên *</label>
                <select id="sel-leave-emp" required>
                  ${employees.map((e) => `<option value="${e.id}">${escapeHtml(e.name)}</option>`).join('')}
                </select>
              </div>
              <div class="office-field-group">
                <label>Từ ngày *</label>
                <input type="date" id="inp-leave-from" value="${ym}-01" required>
              </div>
              <div class="office-field-group">
                <label>Đến ngày *</label>
                <input type="date" id="inp-leave-to" value="${ym}-01" required>
              </div>
            </div>
            <div class="office-grid-2">
              <div class="office-field-group">
                <label>Lý do / Ghi chú</label>
                <input type="text" id="inp-leave-note" placeholder="VD: Nghỉ phép năm...">
              </div>
              <div class="office-field-group">
                <label>File đơn xin nghỉ phép (Ảnh / PDF)</label>
                <input type="file" id="inp-leave-file" accept="image/*,.pdf" required style="padding: 4px;">
              </div>
            </div>
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px;">
              <label style="display: inline-flex; align-items: center; gap: 6px; font-size: 0.78rem; cursor: pointer;">
                <input type="checkbox" id="chk-leave-auto-p" checked>
                <span>Tự động đánh dấu <strong>P</strong> trên Bảng Chấm công & Ăn ca</span>
              </label>
              <button type="submit" id="btn-submit-leave" class="button button-primary button-sm" style="background: #7c3aed; border-color: #7c3aed;">
                <i class="fa-solid fa-cloud-arrow-up"></i> Tải lên & Lưu đơn
              </button>
            </div>
          </form>

          <div id="off-leave-list" style="display: flex; flex-direction: column; gap: 8px;"></div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end;">
          <button type="button" class="button button-outline btn-close-leave-modal">Đóng</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    const listEl = modal.querySelector('#off-leave-list');
    const renderList = () => {
      const items = monthObj.leaveForms || [];
      if (items.length === 0) {
        listEl.innerHTML = `<div style="text-align: center; padding: 20px; color: var(--text-muted); font-size: 0.82rem; border: 1px dashed var(--border-color); border-radius: 8px;">Chưa có đơn xin nghỉ phép nào trong tháng ${monthStr}/${yearStr}.</div>`;
        return;
      }
      listEl.innerHTML = items.map((item) => `
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; padding: 10px 12px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card);">
          <div>
            <div style="font-weight: 700; font-size: 0.85rem;">${escapeHtml(item.empName)} <span style="font-weight: 500; color: var(--text-muted);">(${formatDateVN(item.fromDate)} → ${formatDateVN(item.toDate)})</span></div>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">${escapeHtml(item.note || '')} • <i class="fa-regular fa-file"></i> ${escapeHtml(item.fileName || '')}</div>
          </div>
          <div style="display: flex; gap: 6px; align-items: center;">
            ${item.webViewLink ? `<a href="${escapeHtml(item.webViewLink)}" target="_blank" rel="noopener noreferrer" class="button button-outline button-sm"><i class="fa-brands fa-google-drive"></i> Xem Drive</a>` : ''}
            ${item.localDataUrl ? `<button type="button" class="button button-outline button-sm btn-preview-leave" data-lid="${item.id}"><i class="fa-solid fa-eye"></i> Xem</button>` : ''}
            <button type="button" class="button button-outline button-sm btn-del-leave" data-lid="${item.id}" style="color: var(--danger); border-color: #fecaca;"><i class="fa-solid fa-trash"></i></button>
          </div>
        </div>
      `).join('');

      listEl.querySelectorAll('.btn-preview-leave').forEach((btn) => {
        btn.addEventListener('click', () => {
          const item = items.find((i) => i.id === btn.getAttribute('data-lid'));
          if (item?.localDataUrl) window.open(item.localDataUrl, '_blank');
        });
      });

      listEl.querySelectorAll('.btn-del-leave').forEach((btn) => {
        btn.addEventListener('click', () => {
          const lid = btn.getAttribute('data-lid');
          if (!confirm('Xóa đơn xin nghỉ phép này?')) return;
          monthObj.leaveForms = monthObj.leaveForms.filter((i) => i.id !== lid);
          this.saveLocal();
          renderList();
        });
      });
    };

    modal.querySelector('#form-off-add-leave')?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const empId = modal.querySelector('#sel-leave-emp')?.value;
      const emp = employees.find((x) => x.id === empId);
      const fromDate = modal.querySelector('#inp-leave-from')?.value;
      const toDate = modal.querySelector('#inp-leave-to')?.value;
      const note = modal.querySelector('#inp-leave-note')?.value?.trim() || '';
      const file = modal.querySelector('#inp-leave-file')?.files?.[0];
      const autoP = modal.querySelector('#chk-leave-auto-p')?.checked;
      if (!emp || !file) return;

      const submitBtn = modal.querySelector('#btn-submit-leave');
      submitBtn.disabled = true;
      submitBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải lên...';

      try {
        let driveFileId = '';
        let webViewLink = '';
        if (gdrive && gdrive.isSignedIn() && !gdrive.currentUser?.isOffline) {
          const folderId = await gdrive.ensureFolderPath(['02_QuanLy_VanPhong', 'DonXinNghiPhep', ym]);
          const preloaded = await gdrive.listProjectFiles(folderId);
          const safeName = `${emp.name.replace(/[^\w.\-() ]+/g, '_')}_${Date.now()}_${file.name.replace(/[^\w.\-() ]+/g, '_')}`;
          const res = await gdrive.uploadBinaryFile(safeName, file, file.type || 'application/octet-stream', folderId, preloaded);
          if (res?.id) {
            driveFileId = res.id;
            webViewLink = res.webViewLink || `https://drive.google.com/file/d/${res.id}/view`;
          }
        }

        let localDataUrl = '';
        if (!driveFileId && file.type.startsWith('image/')) {
          localDataUrl = await new Promise((resolve) => {
            const r = new FileReader();
            r.onload = () => resolve(r.result);
            r.readAsDataURL(file);
          });
        }

        monthObj.leaveForms.push({
          id: `LEAVE-${Date.now()}`,
          empId: emp.id,
          empName: emp.name,
          fromDate,
          toDate,
          note,
          fileName: file.name,
          mimeType: file.type,
          driveFileId,
          webViewLink,
          localDataUrl,
          uploadedAt: new Date().toISOString(),
        });

        if (autoP && fromDate && toDate) {
          const rec = monthObj.records[emp.id] || (monthObj.records[emp.id] = { workDays: {}, mealDays: {} });
          const daysCount = getDaysInMonth(ym);
          for (let d = 1; d <= daysCount; d++) {
            const iso = `${ym}-${pad2(d)}`;
            if (iso >= fromDate && iso <= toDate) {
              const { isSunday } = getDayOfWeekLabel(ym, d);
              rec.workDays[pad2(d)] = isSunday ? '' : 'P';
              rec.mealDays[pad2(d)] = 'P';
            }
          }
        }

        monthObj.updatedAt = new Date().toISOString();
        this.saveLocal();
        renderList();
        this.showToast(`Đã lưu đơn xin nghỉ phép của ${emp.name}!`, 'success');
      } catch (err) {
        alert(`Lỗi tải đơn xin nghỉ phép: ${err.message}`);
      } finally {
        submitBtn.disabled = false;
        submitBtn.innerHTML = '<i class="fa-solid fa-cloud-arrow-up"></i> Tải lên & Lưu đơn';
      }
    });

    const closeModal = () => {
      modal.remove();
      this.renderAttendanceTab(tabContainer);
    };
    modal.querySelectorAll('.btn-close-leave-modal').forEach((b) => b.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });
    renderList();
  }

  exportAttendancePdf(ym, scope = 'both') {
    const monthObj = this.data.attendanceByMonth?.[ym];
    if (!monthObj) {
      alert('Tháng này chưa được tạo bảng chấm công.');
      return;
    }
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const mealPrice = Number(monthObj.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const dayHeaders = [];
    for (let d = 1; d <= daysCount; d++) {
      dayHeaders.push({ d, key: pad2(d), ...getDayOfWeekLabel(ym, d) });
    }

    const buildPageHtml = (isMeal) => {
      let grandMealDays = 0;
      let grandMealMoney = 0;
      const rowsHtml = employees.map((emp, idx) => {
        const rec = monthObj.records[emp.id] || {};
        const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
        const totalDays = isMeal
          ? this.calcMealDaysTotal(dayMap, daysCount)
          : this.calcWorkDaysTotal(dayMap, daysCount);
        const money = totalDays * mealPrice;
        if (isMeal) {
          grandMealDays += totalDays;
          grandMealMoney += money;
        }
        return `
          <tr>
            <td class="c-stt">${idx + 1}</td>
            <td class="c-name">${escapeHtml(emp.name)}</td>
            ${dayHeaders.map((h) => {
              const rawVal = dayMap[h.key] ?? '';
              const val = rawVal === 'X' ? 'x' : rawVal;
              return `<td class="c-day ${h.isSunday ? 'sun' : ''}">${escapeHtml(val)}</td>`;
            }).join('')}
            ${isMeal ? `
              <td class="c-tot">${totalDays}</td>
              <td class="c-money">${Math.round(money).toLocaleString('vi-VN')}</td>
              <td class="c-stk">${escapeHtml(emp.bankAccount || '')}</td>
              <td class="c-bank">${escapeHtml(emp.bankName || '')}</td>
            ` : `
              <td class="c-tot">${totalDays}</td>
            `}
          </tr>
        `;
      }).join('');

      return `
        <div class="pdf-page ${isMeal ? 'page-break' : ''}">
          <div class="hdr-company">${escapeHtml(this.data.settings.companyName || '')}</div>
          <div class="hdr-project">${escapeHtml(this.data.settings.projectName || '')}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</div>
          <div class="hdr-title">${isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG'}</div>
          <div class="hdr-month">Tháng ${monthStr}/${yearStr}</div>

          <table>
            <thead>
              <tr>
                <th rowspan="3" class="c-stt">TT</th>
                <th rowspan="3" class="c-name-th">Họ và tên</th>
                <th colspan="${daysCount}">Ngày trong tháng ${monthStr}/${yearStr}</th>
                ${isMeal ? `
                  <th rowspan="3" class="c-tot">Ngày ở CT</th>
                  <th rowspan="3" class="c-money-th">Thành tiền</th>
                  <th rowspan="3" class="c-stk">STK</th>
                  <th rowspan="3" class="c-bank">Ngân hàng</th>
                ` : `
                  <th rowspan="3" class="c-tot-wide">Tổng số công</th>
                `}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="c-day ${h.isSunday ? 'sun' : ''}">${h.label}</th>`).join('')}
              </tr>
              <tr>
                ${dayHeaders.map((h) => `<th class="c-day ${h.isSunday ? 'sun' : ''}">${h.key}</th>`).join('')}
              </tr>
            </thead>
            <tbody>
              ${rowsHtml}
              ${isMeal ? `
                <tr class="row-sum">
                  <td colspan="${2 + daysCount}" style="text-align:center; font-weight:bold;">Tổng số (a)</td>
                  <td class="c-tot"><strong>${grandMealDays} (a)</strong></td>
                  <td class="c-money"><strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')}</strong></td>
                  <td colspan="2"></td>
                </tr>
              ` : ''}
            </tbody>
          </table>

          <div class="footer-wrap">
            <div class="legend-box">
              <div class="legend-title">Chú thích:</div>
              <table>
                <tr><td class="lg-k">NL</td><td>Nghỉ lễ, tết</td></tr>
                <tr><td class="lg-k">CN</td><td>Chủ nhật</td></tr>
                <tr><td class="lg-k">X</td><td>Đi làm</td></tr>
                <tr><td class="lg-k">/</td><td>Làm nửa ngày</td></tr>
                <tr><td class="lg-k">N</td><td>Nghỉ cả ngày</td></tr>
                <tr><td class="lg-k">NH</td><td>Nghỉ hè cùng công ty</td></tr>
                <tr><td class="lg-k">P</td><td>Nghỉ có phép</td></tr>
              </table>
            </div>
            <div class="right-footer">
              ${isMeal ? `
                <div class="meal-summary">
                  <div>- &nbsp; Tiền ăn ca cho các cán bộ/ nhân viên là: ${mealPrice.toLocaleString('vi-VN')} đồng/người/ngày (b)</div>
                  <div>- &nbsp; Thành tiền (axb): &nbsp;&nbsp; <strong>${Math.round(grandMealMoney).toLocaleString('vi-VN')} &nbsp; VNĐ</strong></div>
                </div>
              ` : '<div style="height: 16px;"></div>'}
              <div class="sig-grid">
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.preparerRole || 'Người chấm công')}</div>
                  <div class="sig-img-wrap">${sig.preparerSig ? `<img src="${sig.preparerSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.preparerName || '')}</div>
                </div>
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.directorRole || 'Trưởng BĐH Dự Án')}</div>
                  <div class="sig-img-wrap">${sig.directorSig ? `<img src="${sig.directorSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.directorName || '')}</div>
                </div>
                <div class="sig-col">
                  <div class="sig-role">${escapeHtml(sig.hrRole || 'Phòng Nhân sự & QHCC')}</div>
                  <div class="sig-img-wrap">${sig.hrSig ? `<img src="${sig.hrSig}" alt="">` : ''}</div>
                  <div class="sig-name">${escapeHtml(sig.hrName || '')}</div>
                </div>
              </div>
            </div>
          </div>
        </div>
      `;
    };

    const includeWork = scope === 'both' || scope === 'work';
    const includeMeal = scope === 'both' || scope === 'meal';
    const pdfTitlePrefix = scope === 'work' ? 'Bang_Cham_Cong' : scope === 'meal' ? 'Bang_Cham_An_Ca' : 'Bang_Cham_Cong_An_Ca';

    const html = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>${pdfTitlePrefix}_${monthStr}_${yearStr}</title>
  <style>
    @page { size: A4 landscape; margin: 0; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: "Times New Roman", Times, serif; color: #000; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .pdf-page { width: 100%; padding: 8mm 9mm; }
    .page-break { page-break-before: always; }
    .hdr-company { font-size: 9.5pt; text-transform: uppercase; line-height: 1.3; }
    .hdr-project { font-size: 9.5pt; font-weight: bold; line-height: 1.3; margin-bottom: 4px; }
    .hdr-title { text-align: center; font-size: 13pt; font-weight: bold; margin-top: 2px; }
    .hdr-month { text-align: center; font-size: 10.5pt; font-style: italic; color: #b91c1c; margin-bottom: 6px; }
    table { width: 100%; border-collapse: collapse; font-size: 8.5pt; table-layout: fixed; }
    th, td { border: 1px solid #000; padding: 2px 2px; text-align: center; vertical-align: middle; line-height: 1.25; }
    thead th { font-weight: bold; }
    .c-stt { width: 22px; }
    .c-name-th { width: 118px; text-align: center; }
    .c-name { width: 118px; text-align: left; padding-left: 5px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
    .c-day { width: 18px; font-size: 8pt; }
    .c-tot { width: 44px; }
    .c-tot-wide { width: 64px; }
    .c-money-th { width: 62px; }
    .c-money { width: 62px; text-align: right; padding-right: 4px; }
    .c-stk { width: 66px; font-size: 8pt; }
    .c-bank { width: 38px; font-size: 8pt; }
    .sun { background: #ffff00 !important; }
    .row-sum td { height: 22px; }
    .footer-wrap { display: flex; justify-content: space-between; align-items: flex-start; margin-top: 10px; gap: 16px; }
    .legend-box { width: 175px; font-size: 8.5pt; }
    .legend-title { font-weight: bold; font-style: italic; margin-bottom: 3px; }
    .legend-box table { width: 100%; border: none; font-size: 8.5pt; }
    .legend-box td { border: none; text-align: left; padding: 1px 2px; }
    .lg-k { width: 26px; font-weight: normal; }
    .right-footer { flex: 1; }
    .meal-summary { font-size: 9pt; line-height: 1.45; margin-bottom: 10px; padding-left: 24px; }
    .sig-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; text-align: center; margin-top: 6px; }
    .sig-role { font-size: 9.5pt; font-weight: bold; }
    .sig-img-wrap { height: 84px; display: flex; align-items: center; justify-content: center; margin: 4px 0; }
    .sig-img-wrap img { max-height: 78px; max-width: 190px; object-fit: contain; }
    .sig-name { font-size: 9.5pt; font-weight: bold; }
  </style>
</head>
<body>
  ${includeWork ? buildPageHtml(false) : ''}
  ${includeMeal ? (includeWork ? buildPageHtml(true) : buildPageHtml(true).replace('page-break', '')) : ''}
  <script>
    window.onload = function () {
      setTimeout(function () { window.print(); }, 250);
    };
  <\/script>
</body>
</html>`;

    const win = window.open('', '_blank', 'width=1200,height=820');
    if (!win) {
      alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Vui lòng cho phép pop-up để xuất PDF.');
      return;
    }
    win.document.open();
    win.document.write(html);
    win.document.close();
  }

  async exportAttendanceExcel(ym, scope = 'both') {
    if (!window.ExcelJS) {
      alert('Thư viện ExcelJS chưa sẵn sàng. Vui lòng tải lại trang.');
      return;
    }
    const monthObj = this.getOrCreateMonthAttendance(ym);
    const daysCount = getDaysInMonth(ym);
    const [yearStr, monthStr] = ym.split('-');
    const employees = this.getEmployeesForMonth(ym, { attendanceOnly: true, activeOnly: true });
    const mealPrice = Number(monthObj.mealPrice ?? this.data.settings.mealPrice ?? 50000);
    const sig = this.data.settings.signers || {};

    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin', color: { argb: 'FF000000' } },
      left: { style: 'thin', color: { argb: 'FF000000' } },
      bottom: { style: 'thin', color: { argb: 'FF000000' } },
      right: { style: 'thin', color: { argb: 'FF000000' } },
    };
    const yellowFill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFF00' } };

    const addSigImage = (ws, dataUrl, colStart, rowStart) => {
      if (!dataUrl || !String(dataUrl).startsWith('data:image/')) return;
      const extMatch = dataUrl.match(/^data:image\/(png|jpeg|jpg|webp)/i);
      const ext = extMatch ? (extMatch[1].toLowerCase() === 'jpg' ? 'jpeg' : extMatch[1].toLowerCase()) : 'png';
      if (ext === 'webp') return;
      try {
        const imgId = wb.addImage({ base64: dataUrl, extension: ext });
        ws.addImage(imgId, {
          tl: { col: colStart, row: rowStart },
          ext: { width: 120, height: 48 },
        });
      } catch (_) {}
    };

    const buildSheet = (sheetName, isMeal) => {
      const ws = wb.addWorksheet(sheetName);
      const totalCols = 2 + daysCount + (isMeal ? 4 : 1);

      ws.getCell('A1').value = this.data.settings.companyName;
      ws.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
      ws.getCell('A2').value = `${this.data.settings.projectName}${this.data.settings.location ? ` - ${this.data.settings.location}` : ''}`;
      ws.getCell('A2').font = { name: 'Times New Roman', size: 11, bold: true };

      ws.mergeCells(4, 1, 4, totalCols);
      const titleCell = ws.getCell(4, 1);
      titleCell.value = isMeal ? 'BẢNG CHẤM ĂN CA' : 'BẢNG CHẤM CÔNG';
      titleCell.font = { name: 'Times New Roman', size: 14, bold: true };
      titleCell.alignment = { horizontal: 'center', vertical: 'middle' };

      ws.mergeCells(5, 1, 5, totalCols);
      const subCell = ws.getCell(5, 1);
      subCell.value = `Tháng ${monthStr}/${yearStr}`;
      subCell.font = { name: 'Times New Roman', size: 11, italic: true, color: { argb: 'FFDC2626' } };
      subCell.alignment = { horizontal: 'center', vertical: 'middle' };

      const hRow1 = 7;
      const hRow2 = 8;
      const hRow3 = 9;

      ws.mergeCells(hRow1, 1, hRow3, 1);
      ws.getCell(hRow1, 1).value = 'TT';
      ws.mergeCells(hRow1, 2, hRow3, 2);
      ws.getCell(hRow1, 2).value = 'Họ và tên';
      ws.mergeCells(hRow1, 3, hRow1, 2 + daysCount);
      ws.getCell(hRow1, 3).value = `Ngày trong tháng ${monthStr}/${yearStr}`;

      if (isMeal) {
        const extraLabels = ['Ngày ở CT', 'Thành tiền', 'STK', 'Ngân hàng'];
        extraLabels.forEach((lbl, i) => {
          const col = 3 + daysCount + i;
          ws.mergeCells(hRow1, col, hRow3, col);
          ws.getCell(hRow1, col).value = lbl;
        });
      } else {
        const col = 3 + daysCount;
        ws.mergeCells(hRow1, col, hRow3, col);
        ws.getCell(hRow1, col).value = 'Tổng số công';
      }

      for (let d = 1; d <= daysCount; d++) {
        const col = 2 + d;
        const { label, isSunday } = getDayOfWeekLabel(ym, d);
        ws.getCell(hRow2, col).value = label;
        ws.getCell(hRow3, col).value = pad2(d);
        if (isSunday) {
          ws.getCell(hRow2, col).fill = yellowFill;
          ws.getCell(hRow3, col).fill = yellowFill;
        }
      }

      for (let r = hRow1; r <= hRow3; r++) {
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(r, c);
          cell.font = { name: 'Times New Roman', size: 10, bold: true };
          cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
          cell.border = borderThin;
        }
      }

      const firstEmpRow = hRow3 + 1;
      const lastEmpRow = firstEmpRow + Math.max(0, employees.length - 1);
      const lastDayCol = colLetter(2 + daysCount);
      const countColIdx = 3 + daysCount;
      const countCol = colLetter(countColIdx);
      const moneyColIdx = 4 + daysCount;
      const moneyCol = colLetter(moneyColIdx);
      const sumRowIdx = lastEmpRow + 1;
      const mealPriceRow = isMeal ? sumRowIdx + 2 : 0;
      const mealPriceCol = 'L';

      let rowIdx = firstEmpRow;
      let sumMealDays = 0;
      let sumMealMoney = 0;

      employees.forEach((emp, idx) => {
        const rec = monthObj.records[emp.id] || {};
        const dayMap = isMeal ? (rec.mealDays || {}) : (rec.workDays || {});
        const totalDays = isMeal
          ? this.calcMealDaysTotal(dayMap, daysCount)
          : this.calcWorkDaysTotal(dayMap, daysCount);
        const money = totalDays * mealPrice;
        sumMealDays += totalDays;
        sumMealMoney += money;

        ws.getCell(rowIdx, 1).value = idx + 1;
        ws.getCell(rowIdx, 2).value = emp.name;
        for (let d = 1; d <= daysCount; d++) {
          const col = 2 + d;
          const { isSunday } = getDayOfWeekLabel(ym, d);
          const cell = ws.getCell(rowIdx, col);
          const cellVal = dayMap[pad2(d)] || '';
          cell.value = cellVal === 'X' ? 'x' : cellVal;
          if (isSunday) cell.fill = yellowFill;
        }

        if (isMeal) {
          ws.getCell(rowIdx, countColIdx).value = {
            formula: `COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"X")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"x")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"/")*0.5`,
            result: totalDays,
          };
          const mCell = ws.getCell(rowIdx, moneyColIdx);
          mCell.value = {
            formula: `${countCol}${rowIdx}*$${mealPriceCol}$${mealPriceRow}`,
            result: Math.round(money),
          };
          mCell.numFmt = '#,##0';
          ws.getCell(rowIdx, 5 + daysCount).value = emp.bankAccount || '';
          ws.getCell(rowIdx, 6 + daysCount).value = emp.bankName || '';
        } else {
          ws.getCell(rowIdx, countColIdx).value = {
            formula: `COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"X")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"x")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"NL")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"P")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"p")+COUNTIF(C${rowIdx}:${lastDayCol}${rowIdx},"/")*0.5`,
            result: totalDays,
          };
        }

        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(rowIdx, c);
          cell.font = { name: 'Times New Roman', size: 10 };
          cell.border = borderThin;
          cell.alignment = {
            horizontal: c === 2 ? 'left' : (isMeal && c === moneyColIdx ? 'right' : 'center'),
            vertical: 'middle',
          };
        }
        ws.getRow(rowIdx).height = 20;
        rowIdx++;
      });

      if (isMeal) {
        ws.mergeCells(rowIdx, 1, rowIdx, 2 + daysCount);
        ws.getCell(rowIdx, 1).value = 'Tổng số (a)';
        const totDaysCell = ws.getCell(rowIdx, countColIdx);
        totDaysCell.value = employees.length > 0
          ? { formula: `SUM(${countCol}${firstEmpRow}:${countCol}${lastEmpRow})`, result: sumMealDays }
          : 0;
        totDaysCell.numFmt = '0" (a)"';

        const totMoneyCell = ws.getCell(rowIdx, moneyColIdx);
        totMoneyCell.value = employees.length > 0
          ? { formula: `SUM(${moneyCol}${firstEmpRow}:${moneyCol}${lastEmpRow})`, result: Math.round(sumMealMoney) }
          : 0;
        totMoneyCell.numFmt = '#,##0';
        for (let c = 1; c <= totalCols; c++) {
          const cell = ws.getCell(rowIdx, c);
          cell.font = { name: 'Times New Roman', size: 10, bold: true };
          cell.border = borderThin;
          cell.alignment = { horizontal: c === moneyColIdx ? 'right' : 'center', vertical: 'middle' };
        }
        rowIdx += 2;

        ws.getCell(rowIdx, 6).value = '- Tiền ăn ca cho các cán bộ/ nhân viên là:';
        ws.getCell(rowIdx, 6).font = { name: 'Times New Roman', size: 10 };
        const priceCell = ws.getCell(`${mealPriceCol}${rowIdx}`);
        priceCell.value = mealPrice;
        priceCell.numFmt = '#,##0" đồng/người/ngày (b)"';
        priceCell.font = { name: 'Times New Roman', size: 10, bold: true };

        ws.getCell(rowIdx + 1, 6).value = '- Thành tiền (axb):';
        ws.getCell(rowIdx + 1, 6).font = { name: 'Times New Roman', size: 10 };
        const axbCell = ws.getCell(`${mealPriceCol}${rowIdx + 1}`);
        axbCell.value = {
          formula: `${countCol}${sumRowIdx}*${mealPriceCol}${rowIdx}`,
          result: Math.round(sumMealMoney),
        };
        axbCell.numFmt = '#,##0" VNĐ"';
        axbCell.font = { name: 'Times New Roman', size: 10, bold: true };
      } else {
        rowIdx += 1;
      }

      // Bảng chú thích bên trái
      const legendStart = rowIdx;
      const legends = [
        ['Chú thích:', ''],
        ['NL', 'Nghỉ lễ, tết'],
        ['CN', 'Chủ nhật'],
        ['X', 'Đi làm'],
        ['/', 'Làm nửa ngày'],
        ['N', 'Nghỉ cả ngày'],
        ['NH', 'Nghỉ hè cùng công ty'],
        ['P', 'Nghỉ có phép'],
      ];
      legends.forEach(([k, v], i) => {
        ws.getCell(legendStart + i, 1).value = k;
        ws.getCell(legendStart + i, 2).value = v;
        ws.getCell(legendStart + i, 1).font = { name: 'Times New Roman', size: 9, bold: i === 0 };
        ws.getCell(legendStart + i, 2).font = { name: 'Times New Roman', size: 9, bold: i === 0 };
      });

      // Khu vực chữ ký
      const sigRow = isMeal ? legendStart + 3 : legendStart + 1;
      const colPrep = 7;
      const colDir = Math.max(15, Math.floor(daysCount / 2) + 2);
      const colHr = Math.max(24, daysCount - 2);

      ws.getCell(sigRow, colPrep).value = sig.preparerRole || 'Người chấm công';
      ws.getCell(sigRow, colDir).value = sig.directorRole || 'Trưởng BĐH Dự Án';
      ws.getCell(sigRow, colHr).value = sig.hrRole || 'Phòng Nhân sự & QHCC';
      [colPrep, colDir, colHr].forEach((c) => {
        ws.getCell(sigRow, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(sigRow, c).alignment = { horizontal: 'center' };
      });

      addSigImage(ws, sig.preparerSig, colPrep - 1, sigRow);
      addSigImage(ws, sig.directorSig, colDir - 1, sigRow);
      addSigImage(ws, sig.hrSig, colHr - 1, sigRow);

      const nameRow = sigRow + 4;
      ws.getCell(nameRow, colPrep).value = sig.preparerName || '';
      ws.getCell(nameRow, colDir).value = sig.directorName || '';
      ws.getCell(nameRow, colHr).value = sig.hrName || '';
      [colPrep, colDir, colHr].forEach((c) => {
        ws.getCell(nameRow, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(nameRow, c).alignment = { horizontal: 'center' };
      });

      ws.getColumn(1).width = 5;
      ws.getColumn(2).width = 24;
      for (let d = 1; d <= daysCount; d++) ws.getColumn(2 + d).width = 3.6;
      if (isMeal) {
        ws.getColumn(3 + daysCount).width = 11;
        ws.getColumn(4 + daysCount).width = 14;
        ws.getColumn(5 + daysCount).width = 15;
        ws.getColumn(6 + daysCount).width = 11;
      } else {
        ws.getColumn(3 + daysCount).width = 13;
      }

      ws.pageSetup = {
        paperSize: 9,
        orientation: 'landscape',
        fitToPage: true,
        fitToWidth: 1,
        fitToHeight: 1,
        margins: { left: 0.25, right: 0.25, top: 0.4, bottom: 0.4, header: 0.2, footer: 0.2 },
      };
    };

    if (scope === 'both' || scope === 'work') buildSheet('Cham Cong', false);
    if (scope === 'both' || scope === 'meal') buildSheet('Cham An Ca', true);

    const filePrefix = scope === 'work' ? 'Bang_Cham_Cong' : scope === 'meal' ? 'Bang_Cham_An_Ca' : 'Bang_Cham_Cong_An_Ca';
    const scopeLabel = scope === 'work' ? 'Chấm công' : scope === 'meal' ? 'Chấm ăn ca' : 'Chấm công & Ăn ca';

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${filePrefix}_${monthStr}_${yearStr}.xlsx`;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất file Excel ${scopeLabel} tháng ${monthStr}/${yearStr}!`, 'success');
  }

  // ==================== TAB 2: KPI TUẦN ====================
  renderKpiWeekTab(container) {
    const weeks = this.data.weeklyKpis || [];
    if (!this.selectedWeekId && weeks.length > 0) {
      this.selectedWeekId = weeks[weeks.length - 1].id;
    }
    const activeWeek = weeks.find((w) => w.id === this.selectedWeekId) || null;
    const weekYm = activeWeek?.month || activeWeek?.startDate?.slice(0, 7) || currentMonthIso();
    const employees = this.getEmployeesForMonth(weekYm, { activeOnly: true });
    if (!employees.some((e) => e.id === this.selectedKpiEmpId) && employees[0]) {
      this.selectedKpiEmpId = employees[0].id;
    }
    const activeEmp = employees.find((e) => e.id === this.selectedKpiEmpId) || employees[0];

    let activeEval = null;
    if (activeWeek && activeEmp) {
      if (!activeWeek.evaluations) activeWeek.evaluations = {};
      if (!activeWeek.evaluations[activeEmp.id]) {
        activeWeek.evaluations[activeEmp.id] = this.getDefaultKpiEvalForEmp(activeEmp, 'Tuần', 7);
      }
      activeEval = activeWeek.evaluations[activeEmp.id];
    }

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.98rem;"><i class="fa-solid fa-table-list" style="color: var(--primary);"></i> BẢNG TỔNG HỢP KPI TUẦN</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted);">${escapeHtml(this.data.settings.projectName)} • ${escapeHtml(this.data.settings.location)}</div>
          </div>
          <div class="office-toolbar-group">
            <button type="button" id="btn-kpi-add-week" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Thêm tuần mới
            </button>
            <button type="button" id="btn-kpi-export-week" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7;" ${weeks.length === 0 ? 'disabled' : ''}>
              <i class="fa-solid fa-file-excel"></i> Xuất Excel KPI Tuần
            </button>
          </div>
        </div>

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th rowspan="2">TT</th>
                <th rowspan="2">Tuần</th>
                <th rowspan="2">Từ ngày</th>
                <th rowspan="2">Đến ngày</th>
                <th colspan="3">Sản lượng (Triệu đồng)</th>
                <th colspan="3">IPC (Triệu đồng)</th>
                <th rowspan="2">Điểm KPI TB</th>
                <th rowspan="2">Thao tác</th>
              </tr>
              <tr>
                <th>Kế hoạch</th>
                <th>Kết quả</th>
                <th>Tỷ lệ</th>
                <th>Kế hoạch</th>
                <th>Kết quả</th>
                <th>Tỷ lệ</th>
              </tr>
            </thead>
            <tbody>
              ${weeks.length === 0 ? `
                <tr><td colspan="12" style="text-align: center; padding: 24px; color: var(--text-muted);">Chưa có tuần KPI nào. Bấm <strong>+ Thêm tuần mới</strong> để bắt đầu theo dõi.</td></tr>
              ` : weeks.map((w, idx) => {
                const outRatio = w.outputPlan > 0 ? `${((w.outputActual / w.outputPlan) * 100).toFixed(1)}%` : '—';
                const ipcRatio = w.ipcPlan > 0 ? `${((w.ipcActual / w.ipcPlan) * 100).toFixed(1)}%` : '—';
                const evalList = Object.values(w.evaluations || {});
                const avgKpi = evalList.length > 0
                  ? (evalList.reduce((acc, ev) => acc + this.computeKpiScores(ev).totalScore, 0) / evalList.length).toFixed(2)
                  : '—';
                const isSel = w.id === this.selectedWeekId;
                return `
                  <tr data-week-row="${w.id}" style="cursor: pointer; ${isSel ? 'background: rgba(37,99,235,0.08);' : ''}">
                    <td style="text-align: center;">${idx + 1}</td>
                    <td style="text-align: center;"><strong>${escapeHtml(w.weekCode)}</strong></td>
                    <td style="text-align: center;">${formatDateVN(w.startDate)}</td>
                    <td style="text-align: center;">${formatDateVN(w.endDate)}</td>
                    <td style="text-align: right;">${Number(w.outputPlan || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: right;">${Number(w.outputActual || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: center;">${outRatio}</td>
                    <td style="text-align: right;">${Number(w.ipcPlan || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: right;">${Number(w.ipcActual || 0).toLocaleString('vi-VN', { maximumFractionDigits: 2 })}</td>
                    <td style="text-align: center;">${ipcRatio}</td>
                    <td style="text-align: center;"><strong>${avgKpi}</strong></td>
                    <td style="text-align: center;">
                      <button type="button" class="button button-outline button-sm btn-del-kpi-week" data-week-id="${w.id}" style="color: var(--danger); border-color: #fecaca; padding: 2px 7px;" title="Xóa tuần">
                        <i class="fa-solid fa-trash"></i>
                      </button>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>

      ${activeWeek && activeEmp && activeEval ? this.buildKpiDetailCardHtml({
        mode: 'week',
        title: `BẢNG ĐÁNH GIÁ KPI TUẦN (${formatDateVN(activeWeek.startDate)} - ${formatDateVN(activeWeek.endDate)})`,
        week: activeWeek,
        employees,
        activeEmp,
        ev: activeEval,
      }) : ''}
    `;

    container.querySelector('#btn-kpi-add-week')?.addEventListener('click', () => {
      const lastWeek = weeks[weeks.length - 1];
      let startIso = todayIso();
      if (lastWeek?.endDate) {
        const d = new Date(lastWeek.endDate);
        d.setDate(d.getDate() + 1);
        startIso = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
      }
      const endD = new Date(startIso);
      endD.setDate(endD.getDate() + 6);
      const endIso = `${endD.getFullYear()}-${pad2(endD.getMonth() + 1)}-${pad2(endD.getDate())}`;
      const weekCode = `${startIso.slice(8, 10)}${startIso.slice(5, 7)}`;
      const newW = {
        id: `W-${Date.now()}`,
        month: startIso.slice(0, 7),
        weekCode,
        startDate: startIso,
        endDate: endIso,
        outputPlan: 0,
        outputActual: 0,
        ipcPlan: 0,
        ipcActual: 0,
        evaluations: {},
      };
      this.data.weeklyKpis.push(newW);
      this.selectedWeekId = newW.id;
      this.saveLocal();
      this.renderKpiWeekTab(container);
    });

    container.querySelectorAll('[data-week-row]').forEach((tr) => {
      tr.addEventListener('click', (e) => {
        if (e.target.closest('.btn-del-kpi-week')) return;
        this.selectedWeekId = tr.getAttribute('data-week-row');
        this.renderKpiWeekTab(container);
      });
    });

    container.querySelectorAll('.btn-del-kpi-week').forEach((btn) => {
      btn.addEventListener('click', () => {
        const wid = btn.getAttribute('data-week-id');
        if (!confirm('Xóa tuần KPI này?')) return;
        this.data.weeklyKpis = (this.data.weeklyKpis || []).filter((w) => w.id !== wid);
        if (this.selectedWeekId === wid) this.selectedWeekId = this.data.weeklyKpis[0]?.id || '';
        this.saveLocal();
        this.renderKpiWeekTab(container);
      });
    });

    container.querySelector('#btn-kpi-export-week')?.addEventListener('click', () => {
      this.exportKpiWeekExcel();
    });

    if (activeWeek && activeEmp && activeEval) {
      this.bindKpiDetailEvents(container, {
        mode: 'week',
        week: activeWeek,
        ev: activeEval,
        rerender: () => this.renderKpiWeekTab(container),
      });
    }
  }

  // ==================== TAB 3: KPI THÁNG ====================
  renderKpiMonthTab(container) {
    const ym = this.selectedKpiMonth || currentMonthIso();
    const [yearStr, monthStr] = ym.split('-');
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis?.[ym] || null;
    const allKpiKeys = Object.keys(this.data.monthlyKpis || {}).sort().reverse();
    const savedKpiMonths = allKpiKeys.filter((m) => this.data.monthlyKpis[m]?.status !== 'draft');
    const draftKpiMonths = allKpiKeys.filter((m) => this.data.monthlyKpis[m]?.status === 'draft');
    const isDraft = monthKpi?.status === 'draft';
    const isKpiEditable = Boolean(monthKpi) && (isDraft || this.editingKpiMonth === ym);
    const employees = this.getEmployeesForMonth(ym, { activeOnly: true });

    if (!employees.some((e) => e.id === this.selectedKpiEmpId) && employees[0]) {
      this.selectedKpiEmpId = employees[0].id;
    }

    if (monthKpi) {
      employees.forEach((emp) => {
        if (!monthKpi.evaluations[emp.id]) {
          monthKpi.evaluations[emp.id] = this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
        }
      });
    }

    const activeEmp = employees.find((e) => e.id === this.selectedKpiEmpId) || employees[0];
    const activeEval = monthKpi && activeEmp ? monthKpi.evaluations[activeEmp.id] : null;

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <div class="office-toolbar">
          <div class="office-toolbar-group">
            <label style="font-size: 0.82rem; font-weight: 600;">Tháng KPI:</label>
            ${this.renderMonthPickerHtml('kpi-month-picker', ym, allKpiKeys)}
            ${monthKpi ? `
              <span style="display:inline-flex; align-items:center; gap:5px; padding:3px 9px; border-radius:999px; font-size:0.74rem; font-weight:700; ${isDraft ? 'background:#fef3c7; color:#b45309; border:1px solid #fde68a;' : 'background:#dcfce7; color:#15803d; border:1px solid #bbf7d0;'}">
                <i class="fa-solid ${isDraft ? 'fa-pen-to-square' : 'fa-circle-check'}"></i>
                ${isDraft ? 'Bản nháp (chưa chốt)' : (isKpiEditable ? 'Đang chỉnh sửa' : 'Đã lưu lịch sử')}
              </span>
            ` : ''}
            <button type="button" id="btn-kpi-open-settings" class="button button-outline button-sm" title="Thiết lập thang xếp loại KPI (AA, A, B, C, D) và quy tắc đánh giá">
              <i class="fa-solid fa-sliders"></i> Cài đặt xếp loại
            </button>
            ${monthKpi && isKpiEditable ? `
              <button type="button" id="btn-kpi-random-a" class="button button-outline button-sm" style="color: #059669; border-color: #a7f3d0; background: #ecfdf5;" title="Chấm điểm ngẫu nhiên xếp loại A cho các thành viên đang chọn và tự chia ngược xuống bảng KPI">
                <i class="fa-solid fa-dice"></i> Random A
              </button>
            ` : ''}
          </div>
          ${monthKpi ? `
            <div class="office-toolbar-group">
              ${isKpiEditable ? `
                <button type="button" id="btn-kpi-save-history" class="button button-primary button-sm" style="background: ${isDraft ? '#2563eb' : '#0284c7'}; border-color: ${isDraft ? '#2563eb' : '#0284c7'};" title="Lưu & chốt KPI tháng ${monthStr}/${yearStr} vào lịch sử">
                  <i class="fa-solid fa-floppy-disk"></i> ${isDraft ? 'Lưu & Chốt KPI' : 'Lưu thay đổi'}
                </button>
              ` : `
                <button type="button" id="btn-kpi-edit-mode" class="button button-outline button-sm" style="color: #2563eb; border-color: #bfdbfe; background: #eff6ff;" title="Mở khóa để chỉnh sửa KPI tháng đã lưu">
                  <i class="fa-solid fa-pen-to-square"></i> Chỉnh sửa
                </button>
              `}
              <button type="button" id="btn-kpi-export-month" class="button button-primary button-sm" style="background: #059669; border-color: #059669;">
                <i class="fa-solid fa-file-excel"></i> Xuất Excel KPI Tháng
              </button>
              <button type="button" id="btn-kpi-export-pdf" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;" title="Xuất PDF Bảng tổng hợp & Bảng đánh giá KPI của các thành viên được chọn">
                <i class="fa-solid fa-file-pdf"></i> Xuất PDF (<span id="kpi-pdf-count">${employees.filter((e) => !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(e.id)).length}</span>)
              </button>
              <button type="button" id="btn-kpi-delete-month" class="button button-outline button-sm" style="color: #dc2626; border-color: #fecaca;" title="Xóa KPI tháng ${monthStr}/${yearStr}">
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          ` : ''}
        </div>

        ${savedKpiMonths.length > 0 ? `
          <div class="office-history-pills">
            <span style="font-size: 0.76rem; color: #15803d; font-weight: 700;"><i class="fa-solid fa-box-archive"></i> Lịch sử KPI đã lưu (${savedKpiMonths.length}):</span>
            ${savedKpiMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-kpi-hist-month="${m}">
                <i class="fa-solid fa-check" style="font-size: 0.68rem;"></i> Tháng ${m.split('-')[1]}/${m.split('-')[0]}
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${draftKpiMonths.length > 0 ? `
          <div class="office-history-pills" style="margin-top: 6px;">
            <span style="font-size: 0.76rem; color: #b45309; font-weight: 700;"><i class="fa-solid fa-pen-ruler"></i> Bản nháp chưa chốt (${draftKpiMonths.length}):</span>
            ${draftKpiMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === ym ? 'active' : ''}" data-kpi-hist-month="${m}" style="border-color: #fcd34d; background: ${m === ym ? '#d97706' : '#fffbeb'}; color: ${m === ym ? '#fff' : '#b45309'};">
                Tháng ${m.split('-')[1]}/${m.split('-')[0]} (Nháp)
              </button>
            `).join('')}
          </div>
        ` : ''}

        ${!monthKpi ? `
          <div style="margin-top: 18px; padding: 42px 24px; text-align: center; border: 2px dashed var(--border-color); border-radius: 14px; background: var(--bg-main);">
            <div style="font-size: 2.2rem; color: #94a3b8; margin-bottom: 10px;"><i class="fa-solid fa-award"></i></div>
            <div style="font-size: 1rem; font-weight: 700; color: var(--text-main); margin-bottom: 6px;">
              Tháng ${monthStr}/${yearStr} chưa có bảng đánh giá KPI
            </div>
            <div style="font-size: 0.84rem; color: var(--text-muted); margin-bottom: 18px;">
              Nhấn nút bên dưới để khởi tạo bảng KPI tháng ${monthStr}/${yearStr} (${employees.length} nhân sự), chấm điểm hoặc Random A rồi bấm <strong>Lưu &amp; Chốt KPI</strong> khi hoàn tất.
            </div>
            <button type="button" id="btn-kpi-create-month" class="button button-primary" style="padding: 9px 20px; font-weight: 700;">
              <i class="fa-solid fa-plus"></i> Tạo KPI tháng ${monthStr}/${yearStr}
            </button>
          </div>
        ` : `
          <div style="text-align: center; margin: 10px 0;">
            <div style="font-weight: 800; font-size: 0.96rem;">BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG THÁNG</div>
            <div style="font-size: 0.8rem; color: var(--text-muted);">Kỳ đánh giá: Từ ngày 01/${monthStr}/${yearStr} đến ngày ${pad2(daysCount)}/${monthStr}/${yearStr}</div>
          </div>

          <div class="att-table-wrap">
            <table class="kpi-table">
              <thead>
                <tr>
                  <th style="width: 38px;"><input type="checkbox" id="chk-kpi-pdf-all" title="Chọn / bỏ chọn tất cả thành viên khi xuất PDF" ${employees.every((e) => !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(e.id)) ? 'checked' : ''}></th>
                  <th style="width: 48px;">STT</th>
                  <th>Họ và tên</th>
                  <th>Chức danh</th>
                  <th style="width: 170px;">Tổng điểm hoàn thành CV</th>
                  <th style="width: 140px;">Xếp loại</th>
                </tr>
              </thead>
              <tbody>
                ${employees.map((emp, idx) => {
                  const ev = monthKpi.evaluations[emp.id];
                  const total = this.computeKpiScores(ev).totalScore;
                  const grade = this.getGradeFromScore(total, emp);
                  const isSel = emp.id === activeEmp?.id;
                  const isChecked = !this.selectedKpiPdfEmpIds || this.selectedKpiPdfEmpIds.has(emp.id);
                  return `
                    <tr data-kpi-emp-row="${emp.id}" style="cursor: pointer; ${isSel ? 'background: rgba(37,99,235,0.08);' : ''}">
                      <td style="text-align: center;"><input type="checkbox" class="chk-kpi-pdf-emp" data-emp-id="${emp.id}" ${isChecked ? 'checked' : ''}></td>
                      <td style="text-align: center;">${idx + 1}</td>
                      <td><strong>${escapeHtml(emp.name)}</strong></td>
                      <td>${escapeHtml(emp.role || '')}</td>
                      <td style="text-align: center;">
                        <input type="number" step="0.01" min="0" max="100" class="kpi-input-inline kpi-input-num" data-kpi-target-emp="${emp.id}" value="${total.toFixed(2)}" ${isKpiEditable ? '' : 'disabled'} title="${isKpiEditable ? 'Nhập điểm kết tổng để tự chia ngược ra bảng KPI bên dưới' : 'Bấm nút Chỉnh sửa ở trên để sửa điểm'}" style="font-weight: 800; text-align: center; width: 92px; ${isKpiEditable ? '' : 'opacity:0.85; cursor:not-allowed;'}">
                      </td>
                      <td style="text-align: center;">${grade ? `<span class="badge" style="${this.getGradeBadgeStyle(grade)}">${grade}</span>` : '<span style="color:var(--text-muted);">—</span>'}</td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>
        `}
      </div>

      ${monthKpi && activeEmp && activeEval ? this.buildKpiDetailCardHtml({
        mode: 'month',
        title: `BẢNG ĐÁNH GIÁ KPI THÁNG (${monthStr}/${yearStr})`,
        monthYm: ym,
        employees,
        activeEmp,
        ev: activeEval,
      }) : ''}
    `;

    this.bindMonthPickerEvents(container, 'kpi-month-picker', allKpiKeys, (newYm) => {
      this.selectedKpiMonth = newYm;
      this.renderKpiMonthTab(container);
    });

    container.querySelectorAll('[data-kpi-hist-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedKpiMonth = btn.getAttribute('data-kpi-hist-month');
        this.renderKpiMonthTab(container);
      });
    });

    container.querySelector('#btn-kpi-open-settings')?.addEventListener('click', () => {
      this.currentTab = 'setup';
      this.render();
      setTimeout(() => {
        document.getElementById('off-kpi-settings-card')?.scrollIntoView({ behavior: 'smooth', block: 'start' });
      }, 60);
    });

    container.querySelector('#btn-kpi-create-month')?.addEventListener('click', () => {
      const evals = {};
      employees.forEach((emp) => {
        evals[emp.id] = this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      });
      this.data.monthlyKpis[ym] = {
        month: ym,
        evalDate: `${ym}-${pad2(daysCount)}`,
        status: 'draft',
        evaluations: evals,
        updatedAt: new Date().toISOString(),
      };
      this.editingKpiMonth = ym;
      this.saveLocal();
      this.renderKpiMonthTab(container);
      this.showToast(`Đã tạo bản nháp KPI tháng ${monthStr}/${yearStr}. Hãy chấm điểm rồi bấm "Lưu & Chốt KPI"!`, 'info');
    });

    if (!monthKpi) return;

    container.querySelector('#btn-kpi-edit-mode')?.addEventListener('click', () => {
      this.editingKpiMonth = ym;
      this.renderKpiMonthTab(container);
      this.showToast(`Đã mở khóa chỉnh sửa KPI tháng ${monthStr}/${yearStr}. Bấm "Lưu thay đổi" khi xong!`, 'info');
    });

    container.querySelector('#btn-kpi-save-history')?.addEventListener('click', () => {
      monthKpi.status = 'saved';
      monthKpi.savedAt = new Date().toISOString();
      monthKpi.updatedAt = new Date().toISOString();
      if (this.editingKpiMonth === ym) this.editingKpiMonth = null;
      this.saveLocal(false);
      this.renderKpiMonthTab(container);
      this.showToast(`Đã lưu & chốt KPI tháng ${monthStr}/${yearStr} vào lịch sử!`, 'success');
    });

    container.querySelector('#btn-kpi-delete-month')?.addEventListener('click', () => {
      if (!confirm(`Xóa bảng đánh giá KPI tháng ${monthStr}/${yearStr}?`)) return;
      delete this.data.monthlyKpis[ym];
      if (this.editingKpiMonth === ym) this.editingKpiMonth = null;
      this.saveLocal(false);
      this.renderKpiMonthTab(container);
      this.showToast(`Đã xóa KPI tháng ${monthStr}/${yearStr}.`, 'info');
    });

    container.querySelector('#btn-kpi-random-a')?.addEventListener('click', () => {
      const scale = this.getKpiGradingScale();
      const idxA = scale.findIndex((g) => String(g.label).trim().toUpperCase() === 'A');
      const minA = idxA >= 0 ? Number(scale[idxA].minScore ?? 80) : 80;
      const upperA = idxA > 0 ? Number(scale[idxA - 1].minScore ?? 95) - 0.15 : 94.5;
      const lowBound = Math.min(upperA - 0.5, Math.max(minA + 1, upperA - 3.6));
      const highBound = Math.max(lowBound + 0.5, upperA);

      const checkedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      const targetEmps = checkedIds.length > 0
        ? employees.filter((e) => checkedIds.includes(e.id))
        : employees;

      targetEmps.forEach((emp) => {
        const ev = monthKpi.evaluations[emp.id];
        if (!ev) return;
        const raw = lowBound + Math.random() * (highBound - lowBound);
        const target = Math.round(raw * 100) / 100;
        this.distributeKpiFromTargetScore(ev, target, daysCount);
      });

      this.saveLocal();
      this.renderKpiMonthTab(container);
      this.showToast(`Đã chấm ngẫu nhiên loại A (${lowBound.toFixed(1)}–${highBound.toFixed(1)} điểm) cho ${targetEmps.length} thành viên!`, 'success');
    });

    container.querySelectorAll('[data-kpi-emp-row]').forEach((tr) => {
      tr.addEventListener('click', (e) => {
        if (e.target && (e.target.closest('[data-kpi-target-emp]') || e.target.closest('.chk-kpi-pdf-emp'))) return;
        this.selectedKpiEmpId = tr.getAttribute('data-kpi-emp-row');
        this.renderKpiMonthTab(container);
      });
    });

    const updatePdfSelectionState = () => {
      const checkedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      this.selectedKpiPdfEmpIds = new Set(checkedIds);
      const countEl = container.querySelector('#kpi-pdf-count');
      if (countEl) countEl.textContent = String(checkedIds.length);
      const allChk = container.querySelector('#chk-kpi-pdf-all');
      if (allChk) allChk.checked = checkedIds.length === employees.length && employees.length > 0;
    };

    container.querySelector('#chk-kpi-pdf-all')?.addEventListener('change', (e) => {
      const checked = Boolean(e.target.checked);
      container.querySelectorAll('.chk-kpi-pdf-emp').forEach((c) => { c.checked = checked; });
      updatePdfSelectionState();
    });

    container.querySelectorAll('.chk-kpi-pdf-emp').forEach((chk) => {
      chk.addEventListener('click', (e) => e.stopPropagation());
      chk.addEventListener('change', updatePdfSelectionState);
    });

    container.querySelectorAll('[data-kpi-target-emp]').forEach((inp) => {
      inp.addEventListener('click', (e) => e.stopPropagation());
      inp.addEventListener('change', (e) => {
        const empId = inp.getAttribute('data-kpi-target-emp');
        const target = Math.max(0, Math.min(100, Number(e.target.value) || 0));
        const ev = monthKpi.evaluations[empId];
        if (!ev) return;
        this.distributeKpiFromTargetScore(ev, target, daysCount);
        this.selectedKpiEmpId = empId;
        this.saveLocal();
        this.renderKpiMonthTab(container);
        const empName = employees.find((x) => x.id === empId)?.name || '';
        this.showToast(`Đã chia ngược điểm ${target.toFixed(2)} vào bảng KPI của ${empName}!`, 'success');
      });
    });

    container.querySelector('#btn-kpi-export-month')?.addEventListener('click', () => {
      this.exportKpiMonthExcel(ym);
    });

    container.querySelector('#btn-kpi-export-pdf')?.addEventListener('click', () => {
      const selectedIds = Array.from(container.querySelectorAll('.chk-kpi-pdf-emp:checked')).map((c) => c.getAttribute('data-emp-id'));
      if (selectedIds.length === 0) {
        this.showToast('Vui lòng chọn ít nhất 1 thành viên để xuất PDF!', 'warning');
        return;
      }
      this.exportKpiMonthPdf(ym, selectedIds);
    });

    if (activeEmp && activeEval) {
      this.bindKpiDetailEvents(container, {
        mode: 'month',
        ev: activeEval,
        rerender: () => this.renderKpiMonthTab(container),
      });
      if (!isKpiEditable) {
        container.querySelectorAll('[data-kpi-sec], [data-kpi-coop]').forEach((inp) => {
          inp.disabled = true;
          inp.style.opacity = '0.85';
          inp.style.cursor = 'not-allowed';
        });
      }
    }
  }

  distributeKpiFromTargetScore(ev, targetScore, daysCount = 30) {
    if (!ev) return;
    const clamp = (v, min, max) => Math.max(min, Math.min(max, v));
    const t = clamp(Number(targetScore) || 0, 0, 100);
    const dCount = Math.max(1, Number(daysCount) || 30);

    // 1. Tính mục 6 (Tính hợp tác - 10đ) & mục 5 (Nội quy - 10đ)
    if (t >= 85) {
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = dCount; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    } else if (t >= 70) {
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
      const ruleDays = Math.max(1, dCount - 2);
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = ruleDays; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    } else {
      const coopR = clamp(t / 100, 0.4, 1);
      ev.coopRow = { weight: 1, unit: 'Tháng', plan: 1, actual: Number(coopR.toFixed(2)) };
      const ruleDays = Math.max(1, Math.round(dCount * clamp(t / 100, 0.5, 1)));
      (ev.ruleRows || []).forEach((r, idx) => {
        if (idx < 3) { r.plan = dCount; r.actual = ruleDays; }
        else { r.plan = 'Tốt'; r.actual = 'Tốt'; }
      });
    }

    // 2. Tính mục 4 (Thời gian - 10đ)
    const timeRatioTarget = t >= 90 ? 0.96 : (t >= 75 ? 0.93 : clamp(t / 100, 0.5, 0.95));
    (ev.timeRows || []).forEach((r, idx) => {
      r.plan = dCount;
      const offset = (idx % 2 === 0 ? 0 : -1);
      r.actual = clamp(Math.round(dCount * timeRatioTarget) + offset, 0, dCount);
    });

    // 3. Tính phần điểm còn lại cần phân bổ cho Mục 2 (35đ) & Mục 3 (35đ)
    const preScores = this.computeKpiScores(ev);
    const fixedPts = preScores.timeScore + preScores.ruleScore + preScores.coopScore;
    let rem70 = clamp(t - fixedPts, 0, 70);

    // Nếu t > 70 + fixedPts (vượt 100% ở mục 2 & 3), tăng thêm mục 4 lên tối đa dCount
    if (t - fixedPts > 70) {
      (ev.timeRows || []).forEach((r) => { r.actual = dCount; });
      const s2 = this.computeKpiScores(ev);
      rem70 = clamp(t - (s2.timeScore + s2.ruleScore + s2.coopScore), 0, 70);
    }

    const baseR = rem70 / 70;
    const offsets = [0.01, -0.01, 0, -0.01, -0.01, 0.01, 0, 0.01];
    const applySection = (rows, offsetStart) => {
      (rows || []).forEach((r, i) => {
        r.plan = 1;
        const w = Number(r.weight) || 0;
        if (w <= 0) { r.actual = 0; return; }
        const val = clamp(baseR + offsets[(offsetStart + i) % offsets.length], 0, 1);
        r.actual = Number(val.toFixed(2));
      });
    };
    applySection(ev.qtyRows, 0);
    applySection(ev.qualRows, 4);

    // 4. Hiệu chỉnh sai số vào dòng có trọng số lớn nhất để tổng điểm khớp chính xác targetScore
    const nowScores = this.computeKpiScores(ev);
    const diff = t - nowScores.totalScore;
    const qtyWeightSum = (ev.qtyRows || []).reduce((a, r) => a + (Number(r.weight) || 0), 0);
    if (Math.abs(diff) > 0.0001 && qtyWeightSum > 0) {
      let bestRow = null;
      let bestMaxPts = 0;
      (ev.qtyRows || []).forEach((r) => {
        if ((Number(r.weight) || 0) > bestMaxPts) { bestMaxPts = Number(r.weight) || 0; bestRow = r; }
      });
      if (bestRow && bestMaxPts > 0) {
        const deltaRatio = diff / (35 * bestMaxPts);
        bestRow.actual = Number(clamp((Number(bestRow.actual) || 0) + deltaRatio, 0, 1).toFixed(4));
      }
    }
  }

  buildKpiDetailCardHtml({ mode, title, week, employees, activeEmp, ev }) {
    const scores = this.computeKpiScores(ev);
    const renderSectionRows = (secKey, rows, maxPts, unitLabel) =>
      (rows || []).map((r, i) => {
        const ratio = this.calcKpiRowRatio(r.plan, r.actual);
        const pts = maxPts * (Number(r.weight) || 0) * ratio;
        const isPctSection = secKey === 'qtyRows' || secKey === 'qualRows';
        const fmtPctInput = (v) => {
          const n = Number(v);
          if (!Number.isFinite(n)) return 0;
          return Math.round(n * 1000) / 10;
        };
        return `
          <tr>
            <td style="text-align: center;">${secKey === 'qtyRows' ? `2.${i + 1}` : secKey === 'qualRows' ? `3.${i + 1}` : secKey === 'timeRows' ? `4.${i + 1}` : `5.${i + 1}`}</td>
            <td><input type="text" class="kpi-input-inline" data-kpi-sec="${secKey}" data-idx="${i}" data-field="title" value="${escapeHtml(r.title)}"></td>
            <td><input type="number" step="0.01" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="weight" value="${Number(r.weight || 0)}"></td>
            <td style="text-align: center;">${escapeHtml(r.unit || unitLabel)}</td>
            <td>
              ${isPctSection
                ? `<div style="display:inline-flex;align-items:center;gap:2px;"><input type="number" step="0.1" min="0" max="200" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="plan" data-is-pct="1" value="${fmtPctInput(r.plan)}" style="width:52px;"><span style="font-size:0.74rem;color:var(--text-muted);">%</span></div>`
                : `<input type="text" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="plan" value="${escapeHtml(r.plan)}">`
              }
            </td>
            <td>
              ${isPctSection
                ? `<div style="display:inline-flex;align-items:center;gap:2px;"><input type="number" step="0.1" min="0" max="200" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="actual" data-is-pct="1" value="${fmtPctInput(r.actual)}" style="width:52px;"><span style="font-size:0.74rem;color:var(--text-muted);">%</span></div>`
                : `<input type="text" class="kpi-input-inline kpi-input-num" data-kpi-sec="${secKey}" data-idx="${i}" data-field="actual" value="${escapeHtml(r.actual)}">`
              }
            </td>
            <td style="text-align: center;">${(ratio * 100).toFixed(1)}%</td>
            <td style="text-align: right;"><strong>${pts.toFixed(2)}</strong></td>
          </tr>
        `;
      }).join('');

    return `
      <div class="office-card">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.96rem;">${escapeHtml(title)}</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted);">Nhân sự: <strong>${escapeHtml(activeEmp.name)}</strong> — ${escapeHtml(activeEmp.role || '')}</div>
          </div>
          <div class="office-toolbar-group">
            <label style="font-size: 0.78rem; font-weight: 600;">Chọn nhân sự:</label>
            <select id="sel-kpi-employee" style="padding: 5px 10px; border: 1px solid var(--border-color); border-radius: 7px; background: var(--bg-card); color: var(--text-main);">
              ${employees.map((e) => `<option value="${e.id}" ${e.id === activeEmp.id ? 'selected' : ''}>${escapeHtml(e.name)} (${escapeHtml(e.role || '')})</option>`).join('')}
            </select>
          </div>
        </div>

        ${mode === 'week' && week ? `
          <div class="office-grid-2" style="margin-bottom: 12px; padding: 10px; background: var(--bg-card-subtle); border-radius: 8px;">
            <div class="office-field-group">
              <label>Sản lượng tuần (Triệu đồng) — Kế hoạch / Kết quả</label>
              <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
                <input type="number" step="0.01" id="inp-week-out-plan" value="${Number(week.outputPlan || 0)}" placeholder="Kế hoạch">
                <input type="number" step="0.01" id="inp-week-out-actual" value="${Number(week.outputActual || 0)}" placeholder="Kết quả">
              </div>
            </div>
            <div class="office-field-group">
              <label>IPC tuần (Triệu đồng) — Kế hoạch / Kết quả</label>
              <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
                <input type="number" step="0.01" id="inp-week-ipc-plan" value="${Number(week.ipcPlan || 0)}" placeholder="Kế hoạch">
                <input type="number" step="0.01" id="inp-week-ipc-actual" value="${Number(week.ipcActual || 0)}" placeholder="Kết quả">
              </div>
            </div>
          </div>
        ` : ''}

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width: 52px;">STT</th>
                <th>Nội dung</th>
                <th style="width: 82px;">Trọng số</th>
                <th style="width: 105px;">Đơn vị tính</th>
                <th style="width: 82px;">Đầu kỳ</th>
                <th style="width: 82px;">Cuối kỳ</th>
                <th style="width: 82px;">% TH</th>
                <th style="width: 86px;">Điểm KPI</th>
              </tr>
            </thead>
            <tbody>
              <tr class="kpi-group-row">
                <td style="text-align: center;">2</td>
                <td colspan="6">Khối lượng công việc hoàn thành (35 điểm)</td>
                <td style="text-align: right;">${scores.qtyScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('qtyRows', ev.qtyRows, 35, '% (Hoàn thành)')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">3</td>
                <td colspan="6">Chất lượng công việc hoàn thành (35 điểm)</td>
                <td style="text-align: right;">${scores.qualScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('qualRows', ev.qualRows, 35, '% (Đạt yêu cầu)')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">4</td>
                <td colspan="6">Thời gian hoàn thành công việc (10 điểm)</td>
                <td style="text-align: right;">${scores.timeScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('timeRows', ev.timeRows, 10, 'Ngày')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">5</td>
                <td colspan="6">Tuân thủ nội quy lao động và thời gian làm việc (10 điểm)</td>
                <td style="text-align: right;">${scores.ruleScore.toFixed(2)}</td>
              </tr>
              ${renderSectionRows('ruleRows', ev.ruleRows, 10, 'Ngày')}

              <tr class="kpi-group-row">
                <td style="text-align: center;">6</td>
                <td colspan="6">Tính hợp tác trong công việc (10 điểm)</td>
                <td style="text-align: right;">${scores.coopScore.toFixed(2)}</td>
              </tr>
              <tr>
                <td style="text-align: center;">6.1</td>
                <td>Đánh giá mức độ hợp tác phối hợp công việc</td>
                <td><input type="number" step="0.1" class="kpi-input-inline kpi-input-num" data-kpi-coop="weight" value="${Number(ev.coopRow?.weight ?? 1)}"></td>
                <td style="text-align: center;">${escapeHtml(ev.coopRow?.unit || 'Tháng')}</td>
                <td><input type="text" class="kpi-input-inline kpi-input-num" data-kpi-coop="plan" value="${escapeHtml(ev.coopRow?.plan || 'Tốt')}"></td>
                <td><input type="text" class="kpi-input-inline kpi-input-num" data-kpi-coop="actual" value="${escapeHtml(ev.coopRow?.actual || 'Tốt')}"></td>
                <td style="text-align: center;">${(this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual) * 100).toFixed(0)}%</td>
                <td style="text-align: right;"><strong>${scores.coopScore.toFixed(2)}</strong></td>
              </tr>

              <tr class="kpi-total-row">
                <td colspan="7" style="text-align: right;">TỔNG CỘNG ĐIỂM KPI (Tối đa 100 điểm) — Xếp loại ${this.getGradeFromScore(scores.totalScore)}:</td>
                <td style="text-align: right;">${scores.totalScore.toFixed(2)}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>
    `;
  }

  bindKpiDetailEvents(container, { mode, week, ev, rerender }) {
    container.querySelector('#sel-kpi-employee')?.addEventListener('change', (e) => {
      this.selectedKpiEmpId = e.target.value;
      rerender();
    });

    if (mode === 'week' && week) {
      const bindW = (sel, field) => {
        container.querySelector(sel)?.addEventListener('change', (e) => {
          week[field] = Number(e.target.value) || 0;
          this.saveLocal();
          rerender();
        });
      };
      bindW('#inp-week-out-plan', 'outputPlan');
      bindW('#inp-week-out-actual', 'outputActual');
      bindW('#inp-week-ipc-plan', 'ipcPlan');
      bindW('#inp-week-ipc-actual', 'ipcActual');
    }

    container.querySelectorAll('[data-kpi-sec]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const sec = inp.getAttribute('data-kpi-sec');
        const idx = Number(inp.getAttribute('data-idx'));
        const field = inp.getAttribute('data-field');
        const isPct = inp.getAttribute('data-is-pct') === '1';
        const row = ev[sec]?.[idx];
        if (!row) return;
        if (field === 'weight') {
          row[field] = Number(e.target.value) || 0;
        } else if (isPct) {
          row[field] = (Number(e.target.value) || 0) / 100;
        } else {
          row[field] = e.target.value;
        }
        this.saveLocal();
        rerender();
      });
    });

    container.querySelectorAll('[data-kpi-coop]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const field = inp.getAttribute('data-kpi-coop');
        if (!ev.coopRow) ev.coopRow = { weight: 1, unit: 'Tháng', plan: 'Tốt', actual: 'Tốt' };
        ev.coopRow[field] = field === 'weight' ? Number(e.target.value) || 0 : e.target.value;
        this.saveLocal();
        rerender();
      });
    });
  }

  async exportKpiWeekExcel() {
    if (!window.ExcelJS) { alert('Chưa có ExcelJS'); return; }
    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' },
    };

    const wsSum = wb.addWorksheet('TONG HOP');
    wsSum.getCell('A1').value = this.data.settings.projectName;
    wsSum.getCell('A1').font = { name: 'Times New Roman', size: 11, bold: true };
    wsSum.getCell('A2').value = this.data.settings.location;
    wsSum.mergeCells('A3:L3');
    wsSum.getCell('A3').value = 'BẢNG TỔNG HỢP KPI TUẦN';
    wsSum.getCell('A3').font = { name: 'Times New Roman', size: 13, bold: true };
    wsSum.getCell('A3').alignment = { horizontal: 'center' };

    const headers = ['TT', 'Tháng', 'Tuần', 'Từ ngày', 'Đến ngày', 'SL Kế hoạch', 'SL Kết quả', 'Tỷ lệ SL', 'IPC Kế hoạch', 'IPC Kết quả', 'Tỷ lệ IPC', 'Điểm KPI TB'];
    headers.forEach((h, i) => {
      const c = wsSum.getCell(5, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.alignment = { horizontal: 'center', vertical: 'middle' };
      c.border = borderThin;
    });

    (this.data.weeklyKpis || []).forEach((w, idx) => {
      const r = 6 + idx;
      const evs = Object.values(w.evaluations || {});
      const avg = evs.length ? evs.reduce((a, e) => a + this.computeKpiScores(e).totalScore, 0) / evs.length : 0;
      const outPlan = Number(w.outputPlan || 0);
      const outAct = Number(w.outputActual || 0);
      const ipcPlan = Number(w.ipcPlan || 0);
      const ipcAct = Number(w.ipcActual || 0);

      wsSum.getCell(r, 1).value = idx === 0 ? 1 : { formula: `A${r - 1}+1`, result: idx + 1 };
      wsSum.getCell(r, 2).value = w.month;
      wsSum.getCell(r, 3).value = w.weekCode;
      wsSum.getCell(r, 4).value = formatDateVN(w.startDate);
      wsSum.getCell(r, 5).value = formatDateVN(w.endDate);
      wsSum.getCell(r, 6).value = outPlan;
      wsSum.getCell(r, 7).value = outAct;
      wsSum.getCell(r, 8).value = {
        formula: `IF(F${r}<>0,G${r}/F${r},0)`,
        result: outPlan > 0 ? outAct / outPlan : 0,
      };
      wsSum.getCell(r, 9).value = ipcPlan;
      wsSum.getCell(r, 10).value = ipcAct;
      wsSum.getCell(r, 11).value = {
        formula: `IF(I${r}<>0,J${r}/I${r},0)`,
        result: ipcPlan > 0 ? ipcAct / ipcPlan : 0,
      };
      wsSum.getCell(r, 12).value = Number(avg.toFixed(2));

      for (let i = 1; i <= 12; i++) {
        const c = wsSum.getCell(r, i);
        c.border = borderThin;
        c.font = { name: 'Times New Roman', size: 10 };
        if (i === 8 || i === 11) c.numFmt = '0.0%';
        if (i === 12) c.numFmt = '0.00';
      }
    });

    const activeWeek = (this.data.weeklyKpis || []).find((w) => w.id === this.selectedWeekId);
    if (activeWeek) {
      const weekYm = activeWeek.month || activeWeek.startDate?.slice(0, 7) || currentMonthIso();
      const emp = this.getEmployeesForMonth(weekYm, { activeOnly: true }).find((e) => e.id === this.selectedKpiEmpId);
      const ev = activeWeek.evaluations?.[emp?.id];
      if (emp && ev) {
        const dgSheetName = `DG ${activeWeek.weekCode}`;
        const totalRow = this.writeKpiEvalSheet(wb, dgSheetName, `Tuần: ${formatDateVN(activeWeek.startDate)} - ${formatDateVN(activeWeek.endDate)}`, emp, ev, borderThin);
        const activeIdx = (this.data.weeklyKpis || []).findIndex((w) => w.id === activeWeek.id);
        if (activeIdx >= 0) {
          const rSum = 6 + activeIdx;
          const avgRes = Number(wsSum.getCell(rSum, 12).value || 0);
          wsSum.getCell(rSum, 12).value = { formula: `'${dgSheetName}'!H${totalRow}`, result: avgRes };
        }
      }
    }

    const buf = await wb.xlsx.writeBuffer();
    this.downloadBlob(buf, `KPI_Tuan_${todayIso()}.xlsx`);
  }

  async exportKpiMonthExcel(ym) {
    if (!window.ExcelJS) { alert('Chưa có ExcelJS'); return; }
    const wb = new window.ExcelJS.Workbook();
    const borderThin = {
      top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' },
    };
    const [y, m] = ym.split('-');
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis[ym] || { evaluations: {} };
    const employees = this.getEmployeesForMonth(ym, { activeOnly: true });

    const ws = wb.addWorksheet('Tong hop danh gia');
    ws.getCell('A1').value = this.data.settings.companyName;
    ws.getCell('A1').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('A2').value = `Đơn vị: ${this.data.settings.projectName} - ${this.data.settings.location}`;
    ws.getCell('A2').font = { name: 'Times New Roman', size: 10 };
    ws.mergeCells('A3:E3');
    ws.getCell('A3').value = 'BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG THÁNG CỦA ĐƠN VỊ';
    ws.getCell('A3').font = { name: 'Times New Roman', size: 12, bold: true };
    ws.getCell('A3').alignment = { horizontal: 'center', wrapText: true };
    ws.getRow(3).height = 28;
    ws.mergeCells('A4:E4');
    ws.getCell('A4').value = `Từ ngày 01 tháng ${m} năm ${y} đến ngày ${pad2(daysCount)} tháng ${m} năm ${y}`;
    ws.getCell('A4').font = { name: 'Times New Roman', size: 10, italic: true };
    ws.getCell('A4').alignment = { horizontal: 'center' };

    ['STT', 'Họ và tên', 'Chức danh', 'Tổng điểm hoàn thành CV', 'Xếp loại'].forEach((h, i) => {
      const c = ws.getCell(6, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.border = borderThin;
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    const [yyNum, mmNum] = ym.split('-').map(Number);
    const nextDate = new Date(yyNum, mmNum, 1);
    const nextY = String(nextDate.getFullYear());
    const nextM = String(nextDate.getMonth() + 1).padStart(2, '0');
    const nextDays = getDaysInMonth(`${nextY}-${nextM}`);

    const empSheets = [];
    employees.forEach((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const safeName = `${idx + 1}_${emp.name.split(' ').slice(-2).join(' ')}`.slice(0, 28);
      const totalRow = this.writeKpiEvalSheet(wb, safeName, `Từ ngày 01/${m}/${y} đến ngày ${pad2(daysCount)}/${m}/${y}`, emp, ev, borderThin);
      empSheets.push({ emp, ev, safeName, totalRow });
    });

    // Thêm các sheet Kế hoạch KPI tháng tiếp theo
    employees.forEach((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const planSheetName = `KH_${idx + 1}_${emp.name.split(' ').slice(-2).join(' ')}`.slice(0, 28);
      this.writeKpiEvalSheet(wb, planSheetName, `(Tháng ${nextM}/${nextY})`, emp, ev, borderThin, { isPlan: true, planDays: nextDays });
    });

    empSheets.forEach(({ emp, ev, safeName, totalRow }, idx) => {
      const total = this.computeKpiScores(ev).totalScore;
      const r = 7 + idx;
      ws.getCell(r, 1).value = idx + 1;
      ws.getCell(r, 2).value = emp.name;
      ws.getCell(r, 3).value = emp.role || '';
      ws.getCell(r, 4).value = {
        formula: `'${safeName}'!H${totalRow}`,
        result: Number(total.toFixed(2)),
      };
      ws.getCell(r, 4).numFmt = '0.00';
      const gradeRes = this.getGradeFromScore(total, emp);
      ws.getCell(r, 5).value = gradeRes
        ? { formula: this.buildExcelGradeFormula('D', r), result: gradeRes }
        : '';
      for (let i = 1; i <= 5; i++) {
        const c = ws.getCell(r, i);
        c.border = borderThin;
        c.font = { name: 'Times New Roman', size: 10 };
        c.alignment = { horizontal: i === 2 || i === 3 ? 'left' : 'center', vertical: 'middle' };
      }
    });

    const sigRowSum = 9 + empSheets.length;
    ws.getCell(sigRowSum, 2).value = 'Trưởng Ban ĐHDA';
    ws.getCell(sigRowSum, 2).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum, 2).alignment = { horizontal: 'center' };
    ws.getCell(sigRowSum, 4).value = 'Ban Đầu Tư & Quản Lý Dự Án';
    ws.getCell(sigRowSum, 4).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum, 4).alignment = { horizontal: 'center' };
    ws.getCell(sigRowSum + 4, 2).value = this.data.settings.signers?.directorName || 'Nguyễn Hiếu Thảo';
    ws.getCell(sigRowSum + 4, 2).font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell(sigRowSum + 4, 2).alignment = { horizontal: 'center' };

    ws.getColumn(1).width = 6;
    ws.getColumn(2).width = 24;
    ws.getColumn(3).width = 22;
    ws.getColumn(4).width = 24;
    ws.getColumn(5).width = 14;
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };

    const buf = await wb.xlsx.writeBuffer();
    this.downloadBlob(buf, `KPI_Thang_${m}_${y}.xlsx`);
  }

  writeKpiEvalSheet(wb, sheetName, periodText, emp, ev, borderThin, opts = {}) {
    const isPlan = Boolean(opts.isPlan);
    const planDays = Number(opts.planDays || 30);
    const ws = wb.addWorksheet(sheetName);
    const scores = this.computeKpiScores(ev);
    ws.getCell('A1').value = this.data.settings.companyName;
    ws.getCell('A1').font = { name: 'Times New Roman', size: 10, bold: true };
    ws.getCell('A2').value = this.data.settings.projectName;
    ws.mergeCells('A4:H4');
    ws.getCell('A4').value = isPlan ? 'BẢNG KẾ HOẠCH KPI' : 'BẢNG ĐÁNH GIÁ KPI';
    ws.getCell('A4').font = { name: 'Times New Roman', size: 13, bold: true };
    ws.getCell('A4').alignment = { horizontal: 'center' };
    ws.mergeCells('A5:H5');
    ws.getCell('A5').value = periodText;
    ws.getCell('A5').alignment = { horizontal: 'center' };
    ws.getCell('B6').value = `Họ và tên: ${emp.name}`;
    ws.getCell('F6').value = `Chức danh: ${emp.role || ''}`;

    ['STT', 'Nội dung', 'Trọng số', 'Đơn vị tính', 'Đầu kỳ', 'Cuối kỳ', '% thực hiện', 'Điểm KPI'].forEach((h, i) => {
      const c = ws.getCell(8, i + 1);
      c.value = h;
      c.font = { name: 'Times New Roman', size: 10, bold: true };
      c.border = borderThin;
      c.alignment = { horizontal: 'center' };
    });

    let r = 9;
    // Mục 1: Công việc chuyên môn đảm nhiệm (theo mẫu PDF/XLSM)
    ws.getCell(r, 1).value = 1;
    ws.getCell(r, 2).value = 'Công việc chuyên môn đảm nhiệm';
    for (let c = 1; c <= 8; c++) {
      ws.getCell(r, c).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(r, c).border = borderThin;
    }
    r++;
    const tasks = Array.isArray(emp.kpiTasks) && emp.kpiTasks.length
      ? emp.kpiTasks
      : ['Thực hiện công việc chuyên môn theo phân công của Trưởng ban'];
    tasks.forEach((t, idx) => {
      ws.getCell(r, 1).value = `1.${idx + 1}`;
      ws.getCell(r, 2).value = typeof t === 'object' ? (t.title || '') : t;
      for (let c = 1; c <= 8; c++) {
        const cell = ws.getCell(r, c);
        cell.border = borderThin;
        cell.font = { name: 'Times New Roman', size: 10 };
        cell.alignment = { horizontal: c === 2 ? 'left' : 'center', vertical: 'middle', wrapText: true };
      }
      r++;
    });

    const groupRows = [];
    const writeGroup = (stt, label, score, rows, maxPts, isTextRule = false) => {
      const headerRow = r;
      groupRows.push(headerRow);
      ws.getCell(r, 1).value = stt;
      ws.getCell(r, 2).value = label;
      const firstChild = r + 1;
      const lastChild = r + (rows || []).length;
      if (!isPlan) {
        ws.getCell(r, 8).value = (rows || []).length > 0
          ? { formula: `SUM(H${firstChild}:H${lastChild})`, result: Number(score.toFixed(2)) }
          : 0;
        ws.getCell(r, 8).numFmt = '0.00';
      }
      for (let c = 1; c <= 8; c++) {
        ws.getCell(r, c).font = { name: 'Times New Roman', size: 10, bold: true };
        ws.getCell(r, c).border = borderThin;
      }
      r++;
      (rows || []).forEach((row, idx) => {
        const ratio = this.calcKpiRowRatio(row.plan, row.actual);
        const pts = maxPts * (Number(row.weight) || 0) * ratio;
        ws.getCell(r, 1).value = `${stt}.${idx + 1}`;
        ws.getCell(r, 2).value = row.title;
        ws.getCell(r, 3).value = Number(row.weight || 0);
        ws.getCell(r, 4).value = row.unit || '';
        const planVal = isPlan
          ? ((stt === 2 || stt === 3) ? 1 : ((stt === 4 || (stt === 5 && idx < 3)) ? planDays : 'tốt'))
          : (Number.isFinite(Number(row.plan)) && String(row.plan).trim() !== '' ? Number(row.plan) : row.plan);
        ws.getCell(r, 5).value = planVal;
        if (!isPlan) {
          ws.getCell(r, 6).value = Number.isFinite(Number(row.actual)) && String(row.actual).trim() !== '' ? Number(row.actual) : row.actual;
          ws.getCell(r, 7).value = {
            formula: isTextRule
              ? `IF(OR(F${r}="Tốt",F${r}="tốt"),1,IF(E${r}<>0,F${r}/E${r},0))`
              : `IF(E${r}<>0,F${r}/E${r},0)`,
            result: ratio,
          };
          ws.getCell(r, 8).value = {
            formula: `${maxPts}*C${r}*G${r}`,
            result: Number(pts.toFixed(2)),
          };
        }
        for (let i = 1; i <= 8; i++) {
          const cell = ws.getCell(r, i);
          cell.border = borderThin;
          cell.font = { name: 'Times New Roman', size: 10 };
          if ((stt === 2 || stt === 3) && (i === 5 || i === 6)) cell.numFmt = '0%';
          if (i === 7) cell.numFmt = '0.0%';
          if (i === 8) cell.numFmt = '0.00';
        }
        r++;
      });
    };

    writeGroup(2, 'Khối lượng công việc hoàn thành (35 điểm)', scores.qtyScore, ev.qtyRows, 35, false);
    writeGroup(3, 'Chất lượng công việc hoàn thành (35 điểm)', scores.qualScore, ev.qualRows, 35, false);
    writeGroup(4, 'Thời gian hoàn thành công việc (10 điểm)', scores.timeScore, ev.timeRows, 10, false);
    writeGroup(5, 'Tuân thủ nội quy lao động và thời gian làm việc (10 điểm)', scores.ruleScore, ev.ruleRows, 10, true);

    const coopRowIdx = r;
    groupRows.push(coopRowIdx);
    const coopRatio = this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
    ws.getCell(r, 1).value = 6;
    ws.getCell(r, 2).value = 'Tính hợp tác trong công việc (10 điểm)';
    ws.getCell(r, 3).value = Number(ev.coopRow?.weight ?? 1);
    ws.getCell(r, 4).value = ev.coopRow?.unit || 'Tháng';
    ws.getCell(r, 5).value = isPlan ? 'tốt' : (ev.coopRow?.plan || 'Tốt');
    if (!isPlan) {
      ws.getCell(r, 6).value = ev.coopRow?.actual || 'Tốt';
      ws.getCell(r, 7).value = {
        formula: `IF(OR(F${r}="Tốt",F${r}="tốt"),1,IF(E${r}<>0,F${r}/E${r},0))`,
        result: coopRatio,
      };
      ws.getCell(r, 7).numFmt = '0.0%';
      ws.getCell(r, 8).value = {
        formula: `10*C${r}*G${r}`,
        result: Number(scores.coopScore.toFixed(2)),
      };
      ws.getCell(r, 8).numFmt = '0.00';
    }
    for (let c = 1; c <= 8; c++) ws.getCell(r, c).border = borderThin;
    r++;

    const totalRowIdx = r;
    ws.getCell(r, 2).value = 'TỔNG CỘNG';
    if (!isPlan) {
      ws.getCell(r, 8).value = {
        formula: groupRows.map((gr) => `H${gr}`).join('+'),
        result: Number(scores.totalScore.toFixed(2)),
      };
      ws.getCell(r, 8).numFmt = '0.00';
    }
    for (let c = 1; c <= 8; c++) {
      ws.getCell(r, c).font = { name: 'Times New Roman', size: 11, bold: true };
      ws.getCell(r, c).border = borderThin;
    }

    // Khu vực chữ ký cuối trang (theo mẫu PDF)
    const sig = this.data.settings.signers || {};
    const sigR = r + 2;
    const sigCols = [
      { col: 2, title: 'Cán bộ nhân viên', name: emp.name, img: this.getEmployeeSignature(emp) },
      { col: 4, title: 'Trưởng ban ĐH dự án', name: sig.directorName || 'Nguyễn Hiếu Thảo', img: sig.directorSig },
      { col: 6, title: 'Trưởng ban ĐT & QLDA', name: sig.deptHeadName || '', img: sig.deptHeadSig },
      { col: 8, title: 'Phòng NS & QHCC', name: sig.hrName || 'Đoàn Thu Thủy', img: sig.hrSig },
    ];
    sigCols.forEach((sc) => {
      ws.getCell(sigR, sc.col).value = sc.title;
      ws.getCell(sigR, sc.col).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(sigR, sc.col).alignment = { horizontal: 'center' };
      if (sc.img && String(sc.img).startsWith('data:image/')) {
        try {
          const ext = sc.img.includes('image/png') ? 'png' : 'jpeg';
          const imgId = wb.addImage({ base64: sc.img, extension: ext });
          ws.addImage(imgId, {
            tl: { col: sc.col - 1, row: sigR },
            ext: { width: 105, height: 48 },
          });
        } catch (_) {}
      }
      ws.getCell(sigR + 4, sc.col).value = sc.name;
      ws.getCell(sigR + 4, sc.col).font = { name: 'Times New Roman', size: 10, bold: true };
      ws.getCell(sigR + 4, sc.col).alignment = { horizontal: 'center' };
    });

    ws.getColumn(1).width = 7;
    ws.getColumn(2).width = 48;
    ws.getColumn(3).width = 10;
    ws.getColumn(4).width = 14;
    ws.getColumn(5).width = 10;
    ws.getColumn(6).width = 10;
    ws.getColumn(7).width = 12;
    ws.getColumn(8).width = 12;
    ws.pageSetup = { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 1 };
    return totalRowIdx;
  }

  getEmployeeSignature(emp) {
    if (!emp) return '';
    return emp.signature || this.data?.empSignatures?.[emp.id] || '';
  }

  exportKpiMonthPdf(ym, selectedIds = null) {
    const [y, m] = ym.split('-');
    const daysCount = getDaysInMonth(ym);
    const monthKpi = this.data.monthlyKpis[ym] || { evaluations: {} };
    const allEmployees = this.getEmployeesForMonth(ym, { activeOnly: true });
    const employees = Array.isArray(selectedIds) && selectedIds.length > 0
      ? allEmployees.filter((e) => selectedIds.includes(e.id))
      : allEmployees;
    const sig = this.data.settings.signers || {};

    const sumRowsHtml = employees.map((emp, idx) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const total = this.computeKpiScores(ev).totalScore;
      const grade = this.getGradeFromScore(total, emp);
      return `
        <tr>
          <td class="tc">${idx + 1}</td>
          <td class="tl">${escapeHtml(emp.name)}</td>
          <td class="tl">${escapeHtml(emp.role || '')}</td>
          <td class="tc">${total.toFixed(2).replace('.', ',')}</td>
          <td class="tc">${grade}</td>
        </tr>
      `;
    }).join('');

    const [yyNum, mmNum] = ym.split('-').map(Number);
    const nextDate = new Date(yyNum, mmNum, 1);
    const nextY = String(nextDate.getFullYear());
    const nextM = String(nextDate.getMonth() + 1).padStart(2, '0');
    const nextDays = getDaysInMonth(`${nextY}-${nextM}`);

    const buildEmpKpiPageHtml = (emp, isPlan) => {
      const ev = monthKpi.evaluations?.[emp.id] || this.getDefaultKpiEvalForEmp(emp, 'Tháng', daysCount);
      const scores = this.computeKpiScores(ev);
      const tasks = Array.isArray(emp.kpiTasks) && emp.kpiTasks.length
        ? emp.kpiTasks
        : (ev.qtyRows || []).map((x) => ({ title: x.title }));
      const empSig = this.getEmployeeSignature(emp);

      const renderRows = (stt, rows, maxPts, unitDef, isPct, isTextRule) =>
        (rows || []).map((row, idx) => {
          const ratio = this.calcKpiRowRatio(row.plan, row.actual);
          const pts = maxPts * (Number(row.weight) || 0) * ratio;
          const fmtPlan = isPlan
            ? (isPct ? '100%' : ((stt === 4 || (stt === 5 && idx < 3)) ? nextDays : 'tốt'))
            : (isPct ? `${Math.round(Number(row.plan || 0) * 100)}%` : escapeHtml(row.plan));
          const fmtAct = isPlan ? '' : (isPct ? `${Math.round(Number(row.actual || 0) * 100)}%` : escapeHtml(row.actual));
          const judgeVal = isPlan ? '' : (isTextRule && (String(row.actual).toLowerCase() === 'tốt' || String(row.actual).toLowerCase() === 'tot')
            ? '100'
            : (ratio * 100).toFixed(2).replace(/\.00$/, '').replace('.', ','));
          return `
            <tr>
              <td class="tc">${stt},${idx + 1}</td>
              <td class="tl">${escapeHtml(row.title)}</td>
              <td class="tc">${Math.round((Number(row.weight) || 0) * 100)}%</td>
              <td class="tc">${escapeHtml(row.unit || unitDef)}</td>
              <td class="tc">${fmtPlan}</td>
              <td class="tc">${fmtAct}</td>
              <td class="tc">${isPlan ? '' : `${Math.round(ratio * 100)}%`}</td>
              <td class="tc">${judgeVal}</td>
              <td class="tc"></td>
              <td class="tr">${isPlan ? '' : pts.toFixed(2).replace('.', ',')}</td>
            </tr>
          `;
        }).join('');

      const coopRatio = this.calcKpiRowRatio(ev.coopRow?.plan, ev.coopRow?.actual);
      return `
        <div class="pdf-page page-break">
          <div class="kpi-top-hdr">
            <div><strong>${escapeHtml(this.data.settings.companyName || '')}</strong></div>
            <div><strong>${escapeHtml((this.data.settings.projectName || '').toUpperCase())} (CHC1)</strong></div>
          </div>
          <div class="kpi-main-title">${isPlan ? 'BẢNG KẾ HOẠCH KPI' : 'BẢNG ĐÁNH GIÁ KPI'}</div>
          <div class="kpi-sub-month">(Tháng ${isPlan ? `${nextM}/${nextY}` : `${m}/${y}`})</div>
          <div class="kpi-emp-meta">
            <div>Họ và tên: <strong>${escapeHtml(emp.name)}</strong></div>
            <div>Chức danh: <strong>${escapeHtml(emp.role || '')}</strong></div>
          </div>

          <table class="kpi-detail-tbl">
            <thead>
              <tr>
                <th rowspan="2" style="width:28px;">STT</th>
                <th rowspan="2">Nội dung</th>
                <th rowspan="2" style="width:42px;">Trọng số (%)</th>
                <th rowspan="2" style="width:62px;">Đơn vị tính</th>
                <th colspan="2" style="width:76px;">KPI</th>
                <th rowspan="2" style="width:42px;">% thực hiện</th>
                <th colspan="2" style="width:94px;">Điểm đánh giá</th>
                <th rowspan="2" style="width:44px;">Điểm KPI</th>
              </tr>
              <tr>
                <th style="width:38px;">Đầu tháng</th>
                <th style="width:38px;">Cuối tháng</th>
                <th style="width:47px;">Người đánh giá 1</th>
                <th style="width:47px;">Người đánh giá 2</th>
              </tr>
            </thead>
            <tbody>
              <tr class="grp-peach">
                <td class="tc"><strong>1</strong></td>
                <td colspan="9"><strong>Công việc chuyên môn đảm nhiệm</strong></td>
              </tr>
              ${tasks.map((t, i) => `
                <tr>
                  <td class="tc">1,${i + 1}</td>
                  <td class="tl" colspan="9">${escapeHtml(t.title || t)}</td>
                </tr>
              `).join('')}

              <tr class="grp-peach">
                <td class="tc"><strong>2</strong></td>
                <td colspan="8"><strong>Khối lượng công việc hoàn thành (35 điểm)</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.qtyScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
              ${renderRows(2, ev.qtyRows, 35, '% (Hoàn thành)', true, false)}

              <tr class="grp-peach">
                <td class="tc"><strong>3</strong></td>
                <td colspan="8"><strong>Chất lượng công việc hoàn thành (35 điểm)</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.qualScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
              ${renderRows(3, ev.qualRows, 35, '% (Đạt yêu cầu)', true, false)}

              <tr class="grp-peach">
                <td class="tc"><strong>4</strong></td>
                <td colspan="8"><strong>Thời gian hoàn thành công việc (10 điểm)</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.timeScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
              ${renderRows(4, ev.timeRows, 10, 'Ngày', false, false)}

              <tr class="grp-peach">
                <td class="tc"><strong>5</strong></td>
                <td colspan="8"><strong>Tuân thủ nội quy lao động và thời gian làm việc (10 điểm)</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.ruleScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
              ${renderRows(5, ev.ruleRows, 10, 'Ngày', false, true)}

              <tr class="grp-peach">
                <td class="tc"><strong>6</strong></td>
                <td colspan="8"><strong>Tính hợp tác trong công việc (10 điểm)</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
              <tr>
                <td class="tc"></td>
                <td class="tl"></td>
                <td class="tc">${Math.round((Number(ev.coopRow?.weight) || 1) * 100)}%</td>
                <td class="tc">${escapeHtml(ev.coopRow?.unit || 'Tháng')}</td>
                <td class="tc">${isPlan ? 'tốt' : escapeHtml(ev.coopRow?.plan || 'tốt')}</td>
                <td class="tc">${isPlan ? '' : escapeHtml(ev.coopRow?.actual || 'tốt')}</td>
                <td class="tc">${isPlan ? '' : `${Math.round(coopRatio * 100)}%`}</td>
                <td class="tc">${isPlan ? '' : Math.round(coopRatio * 100)}</td>
                <td class="tc"></td>
                <td class="tr">${isPlan ? '' : scores.coopScore.toFixed(2).replace('.', ',')}</td>
              </tr>

              <tr>
                <td colspan="9" class="tl"><strong>TỔNG CỘNG</strong></td>
                <td class="tr"><strong>${isPlan ? '' : scores.totalScore.toFixed(2).replace('.', ',')}</strong></td>
              </tr>
            </tbody>
          </table>

          <div class="kpi-date-right">Hà Nội, ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
          <div class="sig-grid-4">
            <div class="sig-col">
              <div class="sig-role">Phòng Nhân sự và Quan hệ công chúng</div>
              <div class="sig-img-wrap">${sig.hrSig ? `<img src="${sig.hrSig}" alt="">` : ''}</div>
              <div class="sig-name">${escapeHtml(sig.hrName || 'Đoàn Thu Thủy')}</div>
            </div>
            <div class="sig-col">
              <div class="sig-role">Trưởng ban Đầu tư và Quản lý dự án</div>
              <div class="sig-img-wrap">${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" alt="">` : ''}</div>
              <div class="sig-name">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
            </div>
            <div class="sig-col">
              <div class="sig-role">Trưởng ban ĐH dự án</div>
              <div class="sig-img-wrap">${sig.directorSig ? `<img src="${sig.directorSig}" alt="">` : ''}</div>
              <div class="sig-name">${escapeHtml(sig.directorName || 'Nguyễn Hiếu Thảo')}</div>
            </div>
            <div class="sig-col">
              <div class="sig-role">${isPlan ? 'Người lập' : 'Cán bộ nhân viên'}</div>
              <div class="sig-img-wrap">${empSig ? `<img src="${empSig}" alt="">` : ''}</div>
              <div class="sig-name">${escapeHtml(emp.name)}</div>
            </div>
          </div>
        </div>
      `;
    };

    const evalPagesHtml = employees.map((emp) => buildEmpKpiPageHtml(emp, false)).join('');
    const planPagesHtml = employees.map((emp) => buildEmpKpiPageHtml(emp, true)).join('');

    const html = `<!DOCTYPE html>
<html lang="vi">
<head>
  <meta charset="UTF-8">
  <title>Danh_gia_KPI_thang_${m}_${y}</title>
  <style>
    @page { size: A4 portrait; margin: 0; }
    * { box-sizing: border-box; }
    body { margin: 0; font-family: "Times New Roman", Times, serif; color: #000; background: #fff; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
    .pdf-page { width: 100%; padding: 10mm 11mm; }
    .page-break { page-break-before: always; }
    .sum-title { text-align: center; font-size: 13pt; font-weight: bold; line-height: 1.35; margin: 6px 0 12px; }
    .sum-meta { font-size: 10.5pt; line-height: 1.5; margin-bottom: 12px; }
    table { width: 100%; border-collapse: collapse; }
    th, td { border: 1px solid #000; padding: 3px 4px; vertical-align: middle; }
    .sum-tbl { font-size: 10.5pt; }
    .sum-tbl th { font-weight: bold; text-align: center; padding: 5px 4px; }
    .sum-sig-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 24px; margin-top: 22px; text-align: center; font-size: 10.5pt; }
    .kpi-top-hdr { font-size: 8.5pt; line-height: 1.3; margin-bottom: 4px; }
    .kpi-main-title { text-align: center; font-size: 11.5pt; font-weight: bold; }
    .kpi-sub-month { text-align: center; font-size: 9.5pt; font-style: italic; color: #b91c1c; margin-bottom: 4px; }
    .kpi-emp-meta { display: flex; justify-content: space-between; font-size: 9pt; margin-bottom: 4px; padding: 0 16px; }
    .kpi-detail-tbl { font-size: 7.4pt; line-height: 1.2; }
    .kpi-detail-tbl th { font-weight: bold; text-align: center; background: #f8fafc; }
    .grp-peach td { background: #fde9d9 !important; font-style: italic; }
    .tc { text-align: center; }
    .tl { text-align: left; }
    .tr { text-align: right; }
    .kpi-date-right { text-align: right; font-size: 8.5pt; font-style: italic; margin-top: 6px; padding-right: 14px; }
    .sig-grid-4 { display: grid; grid-template-columns: repeat(4, 1fr); gap: 8px; text-align: center; margin-top: 4px; }
    .sig-role { font-size: 8pt; font-weight: bold; min-height: 22px; }
    .sig-img-wrap { height: 68px; display: flex; align-items: center; justify-content: center; margin: 3px 0; }
    .sig-img-wrap img { max-height: 64px; max-width: 150px; object-fit: contain; }
    .sum-sig-grid .sig-img-wrap { height: 84px; }
    .sum-sig-grid .sig-img-wrap img { max-height: 78px; max-width: 185px; }
    .sig-name { font-size: 8.5pt; font-weight: bold; }
  </style>
</head>
<body>
  <div class="pdf-page">
    <div class="sum-title">BẢNG TỔNG HỢP ĐÁNH GIÁ KẾT QUẢ HOÀN THÀNH CÔNG VIỆC TRONG<br>THÁNG CỦA ĐƠN VỊ</div>
    <div class="sum-meta">
      <div>Đơn vị : <strong>${escapeHtml(this.data.settings.projectName || '')}${this.data.settings.location ? ` - ${escapeHtml(this.data.settings.location)}` : ''}</strong></div>
      <div>Kỳ đánh giá: Từ ngày 01 tháng ${m} năm ${y} đến ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
    </div>
    <table class="sum-tbl">
      <thead>
        <tr>
          <th style="width: 42px;">STT</th>
          <th>Họ và tên</th>
          <th>Chức danh</th>
          <th style="width: 130px;">Tổng điểm hoàn thành CV</th>
          <th style="width: 120px;">Xếp loại hoàn thành công việc</th>
        </tr>
      </thead>
      <tbody>${sumRowsHtml}</tbody>
    </table>
    <div class="sum-sig-grid">
      <div>
        <div style="font-style:italic; margin-bottom:4px;">Ngày ${pad2(daysCount)} tháng ${m} năm ${y}</div>
        <div style="font-weight:bold;">Trưởng Ban ĐHDA</div>
        <div class="sig-img-wrap">${sig.directorSig ? `<img src="${sig.directorSig}" alt="">` : ''}</div>
        <div style="font-weight:bold;">${escapeHtml(sig.directorName || 'Nguyễn Hiếu Thảo')}</div>
      </div>
      <div>
        <div style="font-style:italic; margin-bottom:4px;">Ngày …… tháng …… năm ${y}</div>
        <div style="font-weight:bold;">Ban Đầu Tư &amp; Quản Lý Dự Án</div>
        <div class="sig-img-wrap">${sig.deptHeadSig ? `<img src="${sig.deptHeadSig}" alt="">` : ''}</div>
        <div style="font-weight:bold;">${escapeHtml(sig.deptHeadName || 'Trịnh Thái Toàn')}</div>
      </div>
    </div>
  </div>
  ${evalPagesHtml}
  ${planPagesHtml}
  <script>
    window.onload = function () {
      setTimeout(function () { window.print(); }, 300);
    };
  <\/script>
</body>
</html>`;

    const win = window.open('', '_blank', 'width=1050,height=850');
    if (!win) {
      alert('Trình duyệt đang chặn cửa sổ bật lên (pop-up). Vui lòng cho phép pop-up để xuất PDF.');
      return;
    }
    win.document.open();
    win.document.write(html);
    win.document.close();
  }

  downloadBlob(buf, fileName) {
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = fileName;
    document.body.appendChild(a);
    a.click();
    a.remove();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất file ${fileName}`, 'success');
  }

  // ==================== TAB 4: THIẾT LẬP & DỮ LIỆU ĐẦU VÀO ====================
  renderSetupTab(container) {
    const s = this.data.settings;
    const sig = s.signers || {};
    const empYm = this.selectedSetupEmpMonth || currentMonthIso();
    const [empYear, empMon] = empYm.split('-');
    const employees = this.getEmployeesForMonth(empYm, { activeOnly: false });
    const configuredMonths = Object.keys(this.data.employeesByMonth || {}).sort().reverse();
    const isCustomMonth = Array.isArray(this.data.employeesByMonth?.[empYm]);

    const sigBlock = (keyPrefix, title, roleVal, nameVal, sigVal) => `
      <div class="office-card" style="padding: 12px;">
        <div style="font-weight: 700; font-size: 0.85rem; margin-bottom: 8px;">${title}</div>
        <div class="office-field-group" style="margin-bottom: 8px;">
          <label>Chức danh hiển thị trên phiếu</label>
          <input type="text" data-sig-field="${keyPrefix}Role" value="${escapeHtml(roleVal || '')}">
        </div>
        <div class="office-field-group" style="margin-bottom: 8px;">
          <label>Họ và tên người ký</label>
          <input type="text" data-sig-field="${keyPrefix}Name" value="${escapeHtml(nameVal || '')}">
        </div>
        <div class="sig-preview-box" style="margin-bottom: 8px;">
          ${sigVal ? `<img src="${sigVal}" alt="Chữ ký">` : '<span style="font-size: 0.75rem; color: var(--text-muted);">Chưa có ảnh chữ ký</span>'}
        </div>
        <div style="display: flex; gap: 6px;">
          <input type="file" id="inp-sig-file-${keyPrefix}" accept="image/png,image/jpeg,image/jpg" style="display: none;">
          <button type="button" class="button button-outline button-sm btn-upload-sig" data-sig-key="${keyPrefix}" style="flex: 1;">
            <i class="fa-solid fa-signature"></i> Tải ảnh chữ ký
          </button>
          ${sigVal ? `
            <button type="button" class="button button-outline button-sm btn-clear-sig" data-sig-key="${keyPrefix}" style="color: var(--danger); border-color: #fecaca;">
              <i class="fa-solid fa-trash"></i>
            </button>
          ` : ''}
        </div>
      </div>
    `;

    container.innerHTML = `
      <div class="office-card" style="margin-bottom: 12px;">
        <h3 style="margin: 0 0 12px 0; font-size: 0.96rem;"><i class="fa-solid fa-building" style="color: var(--primary);"></i> Thông tin Dự án & Chấm ăn ca</h3>
        <div class="office-grid-2">
          <div class="office-field-group">
            <label>Tên Công ty</label>
            <input type="text" id="inp-off-company" value="${escapeHtml(s.companyName || '')}">
          </div>
          <div class="office-field-group">
            <label>Tên Dự án / Ban ĐHDA</label>
            <input type="text" id="inp-off-project" value="${escapeHtml(s.projectName || '')}">
          </div>
          <div class="office-field-group">
            <label>Địa điểm</label>
            <input type="text" id="inp-off-location" value="${escapeHtml(s.location || '')}">
          </div>
          <div class="office-field-group">
            <label>Đơn giá tiền ăn ca (VNĐ/ngày)</label>
            <input type="number" id="inp-off-meal-price" value="${Number(s.mealPrice || 50000)}">
          </div>
        </div>
      </div>

      <div class="office-card" style="margin-bottom: 12px;" id="off-kpi-settings-card">
        <div class="office-toolbar" style="margin-bottom: 10px;">
          <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-award" style="color: var(--primary);"></i> Cài đặt Xếp loại KPI &amp; Đánh giá KPI</h3>
          <button type="button" id="btn-kpi-reset-settings" class="button button-outline button-sm" title="Khôi phục thang xếp loại & điểm tối đa mặc định theo quy chuẩn công ty">
            <i class="fa-solid fa-rotate-left"></i> Khôi phục mặc định
          </button>
        </div>
        <div class="office-grid-2" style="gap: 16px;">
          <div>
            <div style="font-weight: 700; font-size: 0.84rem; margin-bottom: 6px;">1. Thang xếp loại KPI (AA, A, B, C, D)</div>
            <div class="att-table-wrap">
              <table class="kpi-table">
                <thead>
                  <tr>
                    <th style="width: 76px;">Xếp loại</th>
                    <th style="width: 110px;">Điểm từ (≥)</th>
                    <th>Ghi chú / Mức hoàn thành</th>
                  </tr>
                </thead>
                <tbody>
                  ${(Array.isArray(s.kpiGradingScale) && s.kpiGradingScale.length ? s.kpiGradingScale : DEFAULT_KPI_GRADING_SCALE).map((g, gi) => `
                    <tr>
                      <td><input type="text" class="kpi-input-inline" data-grade-idx="${gi}" data-grade-field="label" value="${escapeHtml(g.label)}" style="text-align: center; font-weight: 800;"></td>
                      <td><input type="number" step="0.5" min="0" max="100" class="kpi-input-inline kpi-input-num" data-grade-idx="${gi}" data-grade-field="minScore" value="${Number(g.minScore ?? 0)}"></td>
                      <td><input type="text" class="kpi-input-inline" data-grade-idx="${gi}" data-grade-field="desc" value="${escapeHtml(g.desc || '')}"></td>
                    </tr>
                  `).join('')}
                </tbody>
              </table>
            </div>
          </div>

          <div>
            <div style="font-weight: 700; font-size: 0.84rem; margin-bottom: 6px;">2. Cơ cấu điểm đánh giá KPI (Tổng: ${(Number(s.kpiEvalConfig?.qtyMax ?? 35) + Number(s.kpiEvalConfig?.qualMax ?? 35) + Number(s.kpiEvalConfig?.timeMax ?? 10) + Number(s.kpiEvalConfig?.ruleMax ?? 10) + Number(s.kpiEvalConfig?.coopMax ?? 10))} điểm)</div>
            <div class="office-grid-2" style="gap: 8px;">
              <div class="office-field-group">
                <label>Khối lượng công việc (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="qtyMax" value="${Number(s.kpiEvalConfig?.qtyMax ?? 35)}">
              </div>
              <div class="office-field-group">
                <label>Chất lượng công việc (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="qualMax" value="${Number(s.kpiEvalConfig?.qualMax ?? 35)}">
              </div>
              <div class="office-field-group">
                <label>Thời gian hoàn thành (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="timeMax" value="${Number(s.kpiEvalConfig?.timeMax ?? 10)}">
              </div>
              <div class="office-field-group">
                <label>Tuân thủ nội quy (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="ruleMax" value="${Number(s.kpiEvalConfig?.ruleMax ?? 10)}">
              </div>
              <div class="office-field-group">
                <label>Tính hợp tác (tối đa)</label>
                <input type="number" min="0" max="100" data-kpi-cfg="coopMax" value="${Number(s.kpiEvalConfig?.coopMax ?? 10)}">
              </div>
              <div class="office-field-group" style="display:flex; align-items:flex-end; padding-bottom: 6px;">
                <label style="display:flex; align-items:center; gap:6px; cursor:pointer; font-weight:600;">
                  <input type="checkbox" id="chk-kpi-skip-director-grade" ${s.kpiEvalConfig?.skipGradeForDirector ? 'checked' : ''}>
                  Không xếp loại Trưởng ban ĐHDA
                </label>
              </div>
            </div>
          </div>
        </div>
      </div>

      <div class="office-card" style="margin-bottom: 12px;">
        <h3 style="margin: 0 0 12px 0; font-size: 0.96rem;"><i class="fa-solid fa-pen-nib" style="color: var(--primary);"></i> Người lập & Ảnh chữ ký (nhúng trực tiếp khi xuất Excel)</h3>
        <div class="office-grid-3">
          ${sigBlock('preparer', '1. Người chấm công / Người lập', sig.preparerRole, sig.preparerName, sig.preparerSig)}
          ${sigBlock('director', '2. Trưởng BĐH Dự Án', sig.directorRole, sig.directorName, sig.directorSig)}
          ${sigBlock('hr', '3. Phòng Nhân sự & QHCC', sig.hrRole, sig.hrName, sig.hrSig)}
        </div>
      </div>

      <div class="office-card">
        <div class="office-toolbar">
          <div>
            <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-users" style="color: var(--primary);"></i> Danh sách Nhân sự — Tháng ${empMon}/${empYear} (${employees.length} người)</h3>
            <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">
              ${isCustomMonth ? 'Đang dùng danh sách riêng của tháng này.' : 'Đang kế thừa danh sách mặc định / tháng trước (chỉnh sửa sẽ tự lưu riêng cho tháng này).'}
            </div>
          </div>
          <div class="office-toolbar-group">
            <label style="font-size: 0.78rem; font-weight: 600;">Tháng/Năm:</label>
            ${this.renderMonthPickerHtml('setup-emp-month-picker', empYm, configuredMonths)}
            <button type="button" id="btn-off-copy-prev-emp" class="button button-outline button-sm" title="Sao chép danh sách nhân sự từ tháng gần nhất trước đó">
              <i class="fa-solid fa-copy"></i> Sao chép tháng trước
            </button>
            <button type="button" id="btn-off-add-emp" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Thêm nhân viên
            </button>
          </div>
        </div>

        ${configuredMonths.length > 0 ? `
          <div class="office-history-pills">
            <span style="font-size: 0.76rem; color: var(--text-muted); font-weight: 600;"><i class="fa-solid fa-calendar-days"></i> Các tháng đã lưu riêng:</span>
            ${configuredMonths.map((m) => `
              <button type="button" class="office-history-pill ${m === empYm ? 'active' : ''}" data-setup-emp-month="${m}">
                Tháng ${m.split('-')[1]}/${m.split('-')[0]} (${(this.data.employeesByMonth[m] || []).length})
              </button>
            `).join('')}
          </div>
        ` : ''}

        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width: 44px;">STT</th>
                <th>Họ và tên</th>
                <th>Chức danh</th>
                <th>Số TK ngân hàng</th>
                <th style="width: 110px;">Ngân hàng</th>
                <th style="width: 140px;">Chữ ký</th>
                <th style="width: 82px;">Chấm công</th>
                <th style="width: 82px;">Hoạt động</th>
                <th style="width: 64px;">Xóa</th>
              </tr>
            </thead>
            <tbody>
              ${employees.map((emp, idx) => {
                const empSig = this.getEmployeeSignature(emp);
                return `
                <tr>
                  <td style="text-align: center;">${idx + 1}</td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="name" value="${escapeHtml(emp.name)}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="role" value="${escapeHtml(emp.role || '')}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="bankAccount" value="${escapeHtml(emp.bankAccount || '')}"></td>
                  <td><input type="text" class="kpi-input-inline" data-emp-idx="${idx}" data-emp-field="bankName" value="${escapeHtml(emp.bankName || '')}"></td>
                  <td style="text-align: center;">
                    <div style="display:flex; align-items:center; justify-content:center; gap:4px;">
                      <input type="file" id="inp-emp-sig-${idx}" accept="image/png,image/jpeg,image/jpg" style="display:none;" data-emp-sig-file="${idx}">
                      ${empSig
                        ? `<img src="${empSig}" alt="Chữ ký" style="max-height:26px; max-width:68px; object-fit:contain; border:1px solid var(--border-color); border-radius:4px; background:#fff; padding:1px;">
                           <button type="button" class="button button-outline button-sm btn-emp-sig-upload" data-emp-idx="${idx}" title="Đổi ảnh chữ ký" style="padding:2px 6px;"><i class="fa-solid fa-pen"></i></button>
                           <button type="button" class="button button-outline button-sm btn-emp-sig-clear" data-emp-idx="${idx}" title="Xóa chữ ký" style="color:var(--danger); border-color:#fecaca; padding:2px 6px;"><i class="fa-solid fa-xmark"></i></button>`
                        : `<button type="button" class="button button-outline button-sm btn-emp-sig-upload" data-emp-idx="${idx}" style="font-size:0.72rem; padding:2px 7px;"><i class="fa-solid fa-signature"></i> Tải</button>`
                      }
                    </div>
                  </td>
                  <td style="text-align: center;">
                    <input type="checkbox" data-emp-idx="${idx}" data-emp-field="includeAttendance" ${emp.includeAttendance !== false ? 'checked' : ''}>
                  </td>
                  <td style="text-align: center;">
                    <input type="checkbox" data-emp-idx="${idx}" data-emp-field="active" ${emp.active !== false ? 'checked' : ''}>
                  </td>
                  <td style="text-align: center;">
                    <button type="button" class="button button-outline button-sm btn-del-emp" data-emp-idx="${idx}" style="color: var(--danger); border-color: #fecaca; padding: 2px 7px;">
                      <i class="fa-solid fa-trash"></i>
                    </button>
                  </td>
                </tr>
              `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    const bindSetting = (id, key, isNum = false) => {
      container.querySelector(id)?.addEventListener('change', (e) => {
        s[key] = isNum ? Number(e.target.value) || 0 : e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thiết lập văn phòng', 'success');
      });
    };
    bindSetting('#inp-off-company', 'companyName');
    bindSetting('#inp-off-project', 'projectName');
    bindSetting('#inp-off-location', 'location');
    bindSetting('#inp-off-meal-price', 'mealPrice', true);
    bindSetting('#inp-off-meal-note', 'mealNote');

    container.querySelectorAll('[data-grade-idx]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const gi = Number(inp.getAttribute('data-grade-idx'));
        const field = inp.getAttribute('data-grade-field');
        if (!Array.isArray(s.kpiGradingScale)) {
          s.kpiGradingScale = DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g }));
        }
        const row = s.kpiGradingScale[gi];
        if (!row) return;
        row[field] = field === 'minScore' ? Number(e.target.value) || 0 : e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thang xếp loại KPI!', 'success');
      });
    });

    container.querySelectorAll('[data-kpi-cfg]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const field = inp.getAttribute('data-kpi-cfg');
        if (!s.kpiEvalConfig || typeof s.kpiEvalConfig !== 'object') {
          s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
        }
        s.kpiEvalConfig[field] = Number(e.target.value) || 0;
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast('Đã lưu cơ cấu điểm đánh giá KPI!', 'success');
      });
    });

    container.querySelector('#chk-kpi-skip-director-grade')?.addEventListener('change', (e) => {
      if (!s.kpiEvalConfig || typeof s.kpiEvalConfig !== 'object') {
        s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
      }
      s.kpiEvalConfig.skipGradeForDirector = Boolean(e.target.checked);
      this.saveLocal();
      this.showToast('Đã cập nhật quy tắc xếp loại Trưởng ban ĐHDA!', 'success');
    });

    container.querySelector('#btn-kpi-reset-settings')?.addEventListener('click', () => {
      s.kpiGradingScale = DEFAULT_KPI_GRADING_SCALE.map((g) => ({ ...g }));
      s.kpiEvalConfig = { ...DEFAULT_KPI_EVAL_CONFIG };
      this.saveLocal();
      this.renderSetupTab(container);
      this.showToast('Đã khôi phục thang xếp loại & đánh giá KPI mặc định (AA/A/B/C/D)!', 'success');
    });

    container.querySelectorAll('[data-sig-field]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const f = inp.getAttribute('data-sig-field');
        s.signers[f] = e.target.value;
        this.saveLocal();
        this.showToast('Đã lưu thông tin người ký', 'success');
      });
    });

    container.querySelectorAll('.btn-upload-sig').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-sig-key');
        container.querySelector(`#inp-sig-file-${key}`)?.click();
      });
    });

    container.querySelectorAll('input[id^="inp-sig-file-"]').forEach((inp) => {
      inp.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const key = inp.id.replace('inp-sig-file-', '');
        const reader = new FileReader();
        reader.onload = () => {
          s.signers[`${key}Sig`] = reader.result;
          this.saveLocal();
          this.renderSetupTab(container);
          this.showToast('Đã tải ảnh chữ ký & lưu đồng bộ!', 'success');
        };
        reader.readAsDataURL(file);
      });
    });

    container.querySelectorAll('.btn-clear-sig').forEach((btn) => {
      btn.addEventListener('click', () => {
        const key = btn.getAttribute('data-sig-key');
        s.signers[`${key}Sig`] = '';
        this.saveLocal();
        this.renderSetupTab(container);
      });
    });

    this.bindMonthPickerEvents(container, 'setup-emp-month-picker', configuredMonths, (newYm) => {
      this.selectedSetupEmpMonth = newYm;
      this.renderSetupTab(container);
    });

    container.querySelectorAll('[data-setup-emp-month]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedSetupEmpMonth = btn.getAttribute('data-setup-emp-month');
        this.renderSetupTab(container);
      });
    });

    container.querySelector('#btn-off-copy-prev-emp')?.addEventListener('click', () => {
      const map = this.data.employeesByMonth || (this.data.employeesByMonth = {});
      const prevKeys = Object.keys(map).filter((k) => k < empYm && Array.isArray(map[k]) && map[k].length > 0).sort();
      const sourceList = prevKeys.length > 0 ? map[prevKeys[prevKeys.length - 1]] : (this.data.employees || []);
      map[empYm] = this.cloneEmployeesList(sourceList);
      this.saveLocal();
      this.renderSetupTab(container);
      this.showToast(`Đã sao chép ${map[empYm].length} nhân sự sang tháng ${empMon}/${empYear}!`, 'success');
    });

    container.querySelectorAll('[data-emp-idx]').forEach((el) => {
      el.addEventListener('change', (e) => {
        const idx = Number(el.getAttribute('data-emp-idx'));
        const field = el.getAttribute('data-emp-field');
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        emp[field] = el.type === 'checkbox' ? Boolean(e.target.checked) : e.target.value;
        this.saveLocal();
      });
    });

    const syncEmpSigAcrossMonths = (empId, dataUrl) => {
      if (!this.data.empSignatures || typeof this.data.empSignatures !== 'object') {
        this.data.empSignatures = {};
      }
      this.data.empSignatures[empId] = dataUrl;
      (this.data.employees || []).forEach((e) => {
        if (e.id === empId) e.signature = dataUrl;
      });
      Object.values(this.data.employeesByMonth || {}).forEach((list) => {
        if (Array.isArray(list)) {
          list.forEach((e) => {
            if (e.id === empId) e.signature = dataUrl;
          });
        }
      });
    };

    container.querySelectorAll('.btn-emp-sig-upload').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = btn.getAttribute('data-emp-idx');
        container.querySelector(`#inp-emp-sig-${idx}`)?.click();
      });
    });

    container.querySelectorAll('[data-emp-sig-file]').forEach((inp) => {
      inp.addEventListener('change', (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        const idx = Number(inp.getAttribute('data-emp-sig-file'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        const reader = new FileReader();
        reader.onload = () => {
          syncEmpSigAcrossMonths(emp.id, reader.result);
          this.saveLocal();
          this.renderSetupTab(container);
          this.showToast(`Đã lưu chữ ký cho ${emp.name} (áp dụng cho cả xuất PDF/Excel)!`, 'success');
        };
        reader.readAsDataURL(file);
      });
    });

    container.querySelectorAll('.btn-emp-sig-clear').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp) return;
        syncEmpSigAcrossMonths(emp.id, '');
        this.saveLocal();
        this.renderSetupTab(container);
        this.showToast(`Đã xóa chữ ký của ${emp.name}.`, 'info');
      });
    });

    container.querySelector('#btn-off-add-emp')?.addEventListener('click', () => {
      const monthList = this.ensureMonthEmployeesWritable(empYm);
      monthList.push({
        id: `EMP-${Date.now()}`,
        name: 'Nhân viên mới',
        role: 'Kỹ sư hiện trường',
        bankAccount: '',
        bankName: 'BIDV',
        includeAttendance: true,
        active: true,
        kpiTasks: buildDefaultEmployees()[3].kpiTasks.map((t) => ({ ...t })),
      });
      this.saveLocal();
      this.renderSetupTab(container);
    });

    container.querySelectorAll('.btn-del-emp').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-emp-idx'));
        const monthList = this.ensureMonthEmployeesWritable(empYm);
        const emp = monthList[idx];
        if (!emp || !confirm(`Xóa nhân viên "${emp.name}" khỏi danh sách tháng ${empMon}/${empYear}?`)) return;
        monthList.splice(idx, 1);
        this.saveLocal();
        this.renderSetupTab(container);
      });
    });
  }
}

export const officeManager = new OfficeManager();
window.officeManager = officeManager;
