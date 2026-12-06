/**
 * MAIO Finance Module
 * Quản lý Chi tiêu Cá nhân (01_CaNhan) & Quỹ chung Công ty / Dự án (02_QuyChung)
 * Lưu trữ Local-first + Đồng bộ JSON tách biệt lên Google Drive:
 *   - MAIO_Data/03_QuanLy_ChiTieu/01_CaNhan/personal_finance.json  { transactions, investments }
 *   - MAIO_Data/03_QuanLy_ChiTieu/02_QuyChung/company_fund.json      { openingBalance, fund_campaigns, fund_receipts, fund_expenses }
 */

import { gdrive } from '../../core/gdrive.js?v=6.7';

const PERSONAL_CATEGORIES = {
  expense: ['Ăn uống', 'Di chuyển', 'Hóa đơn & Tiện ích', 'Mua sắm', 'Nhà ở', 'Sức khỏe', 'Giải trí', 'Hiếu hỉ / Quà tặng', 'Khác'],
  income: ['Lương', 'Thưởng dự án', 'Phụ cấp', 'Lãi đầu tư / Tiết kiệm', 'Thu nhập khác'],
  transfer: ['Chuyển khoản nội bộ', 'Nạp ví điện tử', 'Rút tiền mặt'],
};

const WALLETS = ['Tiền mặt', 'Ngân hàng', 'Ví điện tử'];

const FUND_EXPENSE_CATEGORIES = ['Liên hoan / Tiếp khách', 'Sinh nhật / Hiếu hỉ', 'Teambuilding', 'Văn phòng phẩm', 'Trà nước / Tiện ích', 'Chi khác'];

function todayIso() {
  const d = new Date();
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function addMonthsIso(dateStr, months) {
  if (!dateStr) return '';
  const parts = dateStr.split('-').map(Number);
  if (parts.length !== 3 || parts.some(isNaN)) return '';
  const d = new Date(parts[0], parts[1] - 1 + Number(months || 0), parts[2]);
  const y = d.getFullYear();
  const m = String(d.getMonth() + 1).padStart(2, '0');
  const day = String(d.getDate()).padStart(2, '0');
  return `${y}-${m}-${day}`;
}

function daysBetween(startIso, endIso) {
  if (!startIso || !endIso) return 0;
  const d1 = new Date(startIso);
  const d2 = new Date(endIso);
  if (isNaN(d1.getTime()) || isNaN(d2.getTime())) return 0;
  return Math.max(0, Math.round((d2 - d1) / (1000 * 60 * 60 * 24)));
}

/**
 * Đọc số tiền thành chữ tiếng Việt chuẩn cho Phiếu Thu
 */
export function numberToVietnameseWords(amount) {
  const num = Math.round(Math.abs(Number(amount) || 0));
  if (num === 0) return 'Không đồng';

  const digits = ['không', 'một', 'hai', 'ba', 'bốn', 'năm', 'sáu', 'bảy', 'tám', 'chín'];
  const units = ['', 'nghìn', 'triệu', 'tỷ', 'nghìn tỷ', 'triệu tỷ'];

  const readThree = (n, showZeroHundred) => {
    const tr = Math.floor(n / 100);
    const ch = Math.floor((n % 100) / 10);
    const dv = n % 10;
    let res = '';

    if (tr > 0 || showZeroHundred) {
      res += `${digits[tr]} trăm`;
    }
    if (ch > 1) {
      res += ` ${digits[ch]} mươi`;
      if (dv === 1) res += ' mốt';
      else if (dv === 4) res += ' tư';
      else if (dv === 5) res += ' lăm';
      else if (dv > 0) res += ` ${digits[dv]}`;
    } else if (ch === 1) {
      res += ' mười';
      if (dv === 5) res += ' lăm';
      else if (dv > 0) res += ` ${digits[dv]}`;
    } else if (dv > 0) {
      if (res) res += ' linh';
      res += ` ${digits[dv]}`;
    }
    return res.trim();
  };

  let temp = num;
  const groups = [];
  while (temp > 0) {
    groups.push(temp % 1000);
    temp = Math.floor(temp / 1000);
  }

  let out = [];
  for (let i = groups.length - 1; i >= 0; i--) {
    const g = groups[i];
    if (g > 0) {
      const showZeroHundred = i < groups.length - 1;
      const chunk = readThree(g, showZeroHundred);
      const unit = units[i] || '';
      out.push(unit ? `${chunk} ${unit}` : chunk);
    }
  }

  const joined = out.join(' ').replace(/\s+/g, ' ').trim();
  return joined.charAt(0).toUpperCase() + joined.slice(1) + ' đồng';
}

class FinanceManager {
  constructor() {
    this.activeMainTab = 'personal'; // 'personal' | 'fund'
    this.activePersonalArea = 'daily'; // 'daily' | 'assets'
    this.isInitialized = false;

    // Dữ liệu 01_CaNhan
    this.personalData = {
      transactions: [],
      investments: [],
    };

    // Dữ liệu 02_QuyChung
    this.fundData = {
      openingBalance: 15000000,
      fund_campaigns: [],
      fund_receipts: [],
      fund_expenses: [],
    };

    // Bộ lọc Khu vực A (Thu chi hàng ngày)
    this.txFilter = {
      month: todayIso().slice(0, 7), // 'YYYY-MM' hoặc 'all'
      type: 'all',
      category: 'all',
      search: '',
    };

    // Trạng thái form khu vực A
    this.txFormType = 'expense';

    // Trạng thái form khu vực B (Tài sản)
    this.assetFormType = 'savings'; // 'savings' | 'stock' | 'crypto'

    // Trạng thái Tab 02: Đợt thu đang chọn
    this.selectedCampaignId = '';
    this.fundExpenseSearch = '';
  }

  getStorageKeys() {
    const email = (gdrive?.currentUser?.email || 'local').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return {
      personal: `maio_finance_personal_${email}`,
      fund: `maio_finance_fund_${email}`,
    };
  }

  init() {
    this.loadFromLocal();
    if (!this.selectedCampaignId && this.fundData.fund_campaigns.length > 0) {
      this.selectedCampaignId = this.fundData.fund_campaigns[0].id;
    }
    this.isInitialized = true;
    this.render();
  }

  createMockPersonalData() {
    const ym = todayIso().slice(0, 7);
    const prevMonthDate = addMonthsIso(`${ym}-15`, -1);
    return {
      transactions: [
        {
          id: 'TX-101',
          type: 'income',
          date: `${ym}-01`,
          amount: 28500000,
          category: 'Lương',
          account: 'Ngân hàng',
          toAccount: '',
          note: 'Lương tháng cố định',
        },
        {
          id: 'TX-102',
          type: 'income',
          date: `${ym}-05`,
          amount: 5500000,
          category: 'Thưởng dự án',
          account: 'Ngân hàng',
          toAccount: '',
          note: 'Thưởng tiến độ dự án CHC1',
        },
        {
          id: 'TX-103',
          type: 'transfer',
          date: `${ym}-06`,
          amount: 3000000,
          category: 'Rút tiền mặt',
          account: 'Ngân hàng',
          toAccount: 'Tiền mặt',
          note: 'Rút tiền mặt chi tiêu tuần',
        },
        {
          id: 'TX-104',
          type: 'transfer',
          date: `${ym}-06`,
          amount: 2000000,
          category: 'Nạp ví điện tử',
          account: 'Ngân hàng',
          toAccount: 'Ví điện tử',
          note: 'Nạp MoMo thanh toán hóa đơn',
        },
        {
          id: 'TX-105',
          type: 'expense',
          date: `${ym}-07`,
          amount: 1450000,
          category: 'Hóa đơn & Tiện ích',
          account: 'Ví điện tử',
          toAccount: '',
          note: 'Tiền điện, nước, Internet tháng',
        },
        {
          id: 'TX-106',
          type: 'expense',
          date: `${ym}-09`,
          amount: 680000,
          category: 'Ăn uống',
          account: 'Tiền mặt',
          toAccount: '',
          note: 'Ăn trưa & cà phê tuần 1',
        },
        {
          id: 'TX-107',
          type: 'expense',
          date: `${ym}-12`,
          amount: 520000,
          category: 'Di chuyển',
          account: 'Ví điện tử',
          toAccount: '',
          note: 'Đổ xăng & gửi xe tháng',
        },
        {
          id: 'TX-108',
          type: 'income',
          date: prevMonthDate,
          amount: 28000000,
          category: 'Lương',
          account: 'Ngân hàng',
          toAccount: '',
          note: 'Lương tháng trước',
        },
        {
          id: 'TX-109',
          type: 'expense',
          date: prevMonthDate,
          amount: 9200000,
          category: 'Nhà ở',
          account: 'Ngân hàng',
          toAccount: '',
          note: 'Tiền thuê nhà & sinh hoạt',
        },
      ],
      investments: [
        {
          id: 'INV-201',
          assetType: 'savings',
          name: 'Tiết kiệm Vietcombank 6T',
          bankName: 'Vietcombank',
          symbol: 'VCB-6M',
          principal: 100000000,
          termMonths: 6,
          interestRate: 5.2,
          startDate: addMonthsIso(todayIso(), -2),
          maturityDate: addMonthsIso(todayIso(), 4),
          quantity: 1,
          avgPrice: 100000000,
          currentPrice: 100000000,
          fee: 0,
          status: 'active',
          note: 'Sổ tiết kiệm online tái tục gốc',
        },
        {
          id: 'INV-202',
          assetType: 'stock',
          name: 'Cổ phiếu FPT',
          bankName: 'TCBS',
          symbol: 'FPT',
          principal: 128500000,
          termMonths: 0,
          interestRate: 0,
          startDate: addMonthsIso(todayIso(), -3),
          maturityDate: '',
          quantity: 1000,
          avgPrice: 128500,
          currentPrice: 141000,
          fee: 150000,
          status: 'active',
          note: 'Nắm giữ dài hạn',
        },
        {
          id: 'INV-203',
          assetType: 'crypto',
          name: 'Bitcoin (BTC)',
          bankName: 'Binance',
          symbol: 'BTC',
          principal: 95000000,
          termMonths: 0,
          interestRate: 0,
          startDate: addMonthsIso(todayIso(), -1),
          maturityDate: '',
          quantity: 0.04,
          avgPrice: 2375000000,
          currentPrice: 2520000000,
          fee: 95000,
          status: 'active',
          note: 'DCA hàng tháng',
        },
      ],
    };
  }

  createMockFundData() {
    const today = todayIso();
    const ym = today.slice(0, 7);
    return {
      openingBalance: 15000000,
      fund_campaigns: [
        {
          id: 'CMP-01',
          name: 'Quỹ Công đoàn & Sinh nhật Quý 4/2026',
          amountPerPerson: 500000,
          dueDate: `${ym}-25`,
          members: [
            'Nguyễn Văn An',
            'Trần Thị Bình',
            'Lê Hoàng Cường',
            'Phạm Minh Đức',
            'Vũ Thu Hà',
            'Hoàng Quốc Khánh',
          ],
          description: 'Đóng góp quỹ sinh hoạt chung phòng Ban QLDA',
        },
        {
          id: 'CMP-02',
          name: 'Quỹ Teambuilding Dự án CHC1',
          amountPerPerson: 1000000,
          dueDate: addMonthsIso(today, 1),
          members: [
            'Nguyễn Văn An',
            'Trần Thị Bình',
            'Lê Hoàng Cường',
            'Phạm Minh Đức',
          ],
          description: 'Kinh phí dã ngoại cuối năm của tổ dự án',
        },
      ],
      fund_receipts: [
        {
          id: 'REC-001',
          receiptNo: 'PT-2026-001',
          campaignId: 'CMP-01',
          memberName: 'Nguyễn Văn An',
          amount: 500000,
          paidDate: `${ym}-03`,
          method: 'CK',
          note: 'Chuyển khoản VCB',
        },
        {
          id: 'REC-002',
          receiptNo: 'PT-2026-002',
          campaignId: 'CMP-01',
          memberName: 'Trần Thị Bình',
          amount: 500000,
          paidDate: `${ym}-04`,
          method: 'Tiền mặt',
          note: 'Nộp trực tiếp cho thủ quỹ',
        },
        {
          id: 'REC-003',
          receiptNo: 'PT-2026-003',
          campaignId: 'CMP-01',
          memberName: 'Lê Hoàng Cường',
          amount: 300000,
          paidDate: `${ym}-05`,
          method: 'CK',
          note: 'Nộp trước 300k, còn thiếu 200k',
        },
        {
          id: 'REC-004',
          receiptNo: 'PT-2026-004',
          campaignId: 'CMP-02',
          memberName: 'Nguyễn Văn An',
          amount: 1000000,
          paidDate: `${ym}-08`,
          method: 'CK',
          note: 'Đã đóng đủ',
        },
      ],
      fund_expenses: [
        {
          id: 'EXP-001',
          voucherNo: 'PC-2026-001',
          content: 'Mua bánh kem & hoa quả sinh nhật tháng',
          amount: 1250000,
          receiver: 'Vũ Thu Hà (Hành chính)',
          date: `${ym}-06`,
          category: 'Sinh nhật / Hiếu hỉ',
          note: 'Có hóa đơn bán lẻ đính kèm',
        },
        {
          id: 'EXP-002',
          voucherNo: 'PC-2026-002',
          content: 'Chi nước uống, trà cà phê tiếp khách BQL',
          amount: 480000,
          receiver: 'Nguyễn Văn An',
          date: `${ym}-10`,
          category: 'Liên hoan / Tiếp khách',
          note: 'Thanh toán siêu thị Winmart',
        },
      ],
    };
  }

  loadFromLocal() {
    const keys = this.getStorageKeys();
    try {
      const rawP = localStorage.getItem(keys.personal);
      if (rawP) {
        const parsed = JSON.parse(rawP);
        this.personalData = {
          transactions: Array.isArray(parsed.transactions) ? parsed.transactions : [],
          investments: Array.isArray(parsed.investments) ? parsed.investments : [],
        };
      } else {
        this.personalData = this.createMockPersonalData();
        this.savePersonalLocal();
      }
    } catch (e) {
      this.personalData = this.createMockPersonalData();
    }

    try {
      const rawF = localStorage.getItem(keys.fund);
      if (rawF) {
        const parsed = JSON.parse(rawF);
        this.fundData = {
          openingBalance: Number(parsed.openingBalance) || 0,
          fund_campaigns: Array.isArray(parsed.fund_campaigns) ? parsed.fund_campaigns : [],
          fund_receipts: Array.isArray(parsed.fund_receipts) ? parsed.fund_receipts : [],
          fund_expenses: Array.isArray(parsed.fund_expenses) ? parsed.fund_expenses : [],
        };
      } else {
        this.fundData = this.createMockFundData();
        this.saveFundLocal();
      }
    } catch (e) {
      this.fundData = this.createMockFundData();
    }
  }

  savePersonalLocal() {
    const keys = this.getStorageKeys();
    try {
      localStorage.setItem(keys.personal, JSON.stringify(this.personalData));
    } catch (e) {}
  }

  saveFundLocal() {
    const keys = this.getStorageKeys();
    try {
      localStorage.setItem(keys.fund, JSON.stringify(this.fundData));
    } catch (e) {}
  }

  // ==================== FORMATTERS ====================
  formatMoney(val) {
    const num = Math.round(Number(val) || 0);
    return `${num.toLocaleString('vi-VN')} đ`;
  }

  formatNumberDots(val) {
    const num = Number(val);
    if (isNaN(num)) return '0';
    return Math.round(num).toLocaleString('vi-VN');
  }

  parseFormattedNumber(str) {
    if (typeof str === 'number') return str;
    const cleaned = String(str || '').replace(/[^\d-]/g, '');
    return Number(cleaned) || 0;
  }

  formatDateVN(isoStr) {
    if (!isoStr) return '—';
    const parts = String(isoStr).split('-');
    if (parts.length !== 3) return isoStr;
    return `${parts[2]}/${parts[1]}/${parts[0]}`;
  }

  escapeHtml(str) {
    return String(str || '')
      .replace(/&/g, '&amp;')
      .replace(/</g, '&lt;')
      .replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;');
  }

  bindMoneyInput(inputEl) {
    if (!inputEl) return;
    inputEl.addEventListener('input', () => {
      const digits = inputEl.value.replace(/[^\d]/g, '');
      if (!digits) {
        inputEl.value = '';
        return;
      }
      inputEl.value = Number(digits).toLocaleString('vi-VN');
    });
  }

  showToast(msg, type = 'info') {
    if (typeof window.showToast === 'function') {
      window.showToast(msg, type);
      return;
    }
    const existing = document.getElementById('maio-finance-toast');
    if (existing) existing.remove();
    const div = document.createElement('div');
    div.id = 'maio-finance-toast';
    const bg = type === 'success' ? '#059669' : type === 'error' ? '#dc2626' : '#0284c7';
    div.style.cssText = `position: fixed; bottom: 24px; right: 24px; z-index: 99999; background: ${bg}; color: #fff; padding: 10px 16px; border-radius: 8px; font-size: 0.84rem; font-weight: 600; box-shadow: 0 8px 20px rgba(0,0,0,0.2);`;
    div.textContent = msg;
    document.body.appendChild(div);
    setTimeout(() => div.remove(), 3200);
  }

  // ==================== GOOGLE DRIVE SYNC ====================
  async syncToDrive() {
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) {
      this.showToast('Đang ở chế độ Local. Hãy đăng nhập Google Drive để đồng bộ đám mây.', 'info');
      return;
    }
    try {
      this.showToast('Đang đồng bộ 01_CaNhan & 02_QuyChung lên Google Drive...', 'info');
      const folderPersonal = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '01_CaNhan']);
      const folderFund = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '02_QuyChung']);

      await gdrive.saveJsonFile(
        'personal_finance.json',
        {
          schema: 'maio_personal_finance_v1',
          updatedAt: new Date().toISOString(),
          ...this.personalData,
        },
        folderPersonal
      );

      await gdrive.saveJsonFile(
        'company_fund.json',
        {
          schema: 'maio_company_fund_v1',
          updatedAt: new Date().toISOString(),
          ...this.fundData,
        },
        folderFund
      );

      this.showToast('Đã đồng bộ thành công lên MAIO_Data/03_QuanLy_ChiTieu!', 'success');
    } catch (err) {
      console.error('Finance Drive sync error:', err);
      this.showToast(`Lỗi đồng bộ Drive: ${err.message || err}`, 'error');
    }
  }

  async loadFromDrive() {
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) {
      this.showToast('Hãy đăng nhập Google Drive để tải dữ liệu từ đám mây.', 'info');
      return;
    }
    try {
      this.showToast('Đang tải dữ liệu từ MAIO_Data/03_QuanLy_ChiTieu...', 'info');
      const folderPersonal = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '01_CaNhan']);
      const folderFund = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '02_QuyChung']);

      const pFiles = await gdrive.listProjectFiles(folderPersonal);
      const pFile = (pFiles || []).find((f) => f.name === 'personal_finance.json');
      if (pFile) {
        const pJson = await gdrive.readJsonFile(pFile.id);
        if (pJson) {
          this.personalData = {
            transactions: Array.isArray(pJson.transactions) ? pJson.transactions : [],
            investments: Array.isArray(pJson.investments) ? pJson.investments : [],
          };
          this.savePersonalLocal();
        }
      }

      const fFiles = await gdrive.listProjectFiles(folderFund);
      const fFile = (fFiles || []).find((f) => f.name === 'company_fund.json');
      if (fFile) {
        const fJson = await gdrive.readJsonFile(fFile.id);
        if (fJson) {
          this.fundData = {
            openingBalance: Number(fJson.openingBalance) || 0,
            fund_campaigns: Array.isArray(fJson.fund_campaigns) ? fJson.fund_campaigns : [],
            fund_receipts: Array.isArray(fJson.fund_receipts) ? fJson.fund_receipts : [],
            fund_expenses: Array.isArray(fJson.fund_expenses) ? fJson.fund_expenses : [],
          };
          this.saveFundLocal();
        }
      }

      this.render();
      this.showToast('Đã tải dữ liệu Chi tiêu từ Google Drive!', 'success');
    } catch (err) {
      console.error('Finance Drive load error:', err);
      this.showToast(`Lỗi tải từ Drive: ${err.message || err}`, 'error');
    }
  }

  // ==================== TÍNH TOÁN CHỈ SỐ ====================
  computePersonalStats() {
    const ym = todayIso().slice(0, 7);
    let monthIncome = 0;
    let monthExpense = 0;
    const balances = { 'Tiền mặt': 0, 'Ngân hàng': 0, 'Ví điện tử': 0 };

    (this.personalData.transactions || []).forEach((tx) => {
      const amt = Number(tx.amount) || 0;
      const acc = tx.account || 'Ngân hàng';
      if (balances[acc] === undefined) balances[acc] = 0;

      if (tx.type === 'income') {
        balances[acc] += amt;
        if (String(tx.date || '').startsWith(ym)) monthIncome += amt;
      } else if (tx.type === 'expense') {
        balances[acc] -= amt;
        if (String(tx.date || '').startsWith(ym)) monthExpense += amt;
      } else if (tx.type === 'transfer') {
        balances[acc] -= amt;
        const toAcc = tx.toAccount || 'Tiền mặt';
        if (balances[toAcc] === undefined) balances[toAcc] = 0;
        balances[toAcc] += amt;
      }
    });

    const totalBalance = Object.values(balances).reduce((s, v) => s + v, 0);
    return { monthIncome, monthExpense, balances, totalBalance };
  }

  computeInvestmentMetrics(inv) {
    if (inv.assetType === 'savings') {
      const principal = Number(inv.principal) || 0;
      const rate = Number(inv.interestRate) || 0;
      const term = Number(inv.termMonths) || 0;
      const expectedInterest = Math.round(principal * (rate / 100) * (term / 12));
      const maturityDate = inv.maturityDate || addMonthsIso(inv.startDate, term);
      const daysElapsed = daysBetween(inv.startDate, todayIso());
      const accrued = inv.status === 'settled'
        ? (Number(inv.settledAmount) || principal) - principal
        : Math.min(expectedInterest, Math.round(principal * (rate / 100) * (daysElapsed / 365)));
      const currentValue = inv.status === 'settled' ? Number(inv.settledAmount) || principal : principal + accrued;
      return {
        cost: principal,
        currentValue,
        profit: currentValue - principal,
        expectedInterest,
        maturityDate,
      };
    }

    const qty = Number(inv.quantity) || 0;
    const avg = Number(inv.avgPrice) || 0;
    const cur = Number(inv.currentPrice) || avg;
    const fee = Number(inv.fee) || 0;
    const cost = Math.round(qty * avg + fee);
    const currentValue = inv.status === 'settled' ? Number(inv.settledAmount) || Math.round(qty * cur) : Math.round(qty * cur);
    return {
      cost,
      currentValue,
      profit: currentValue - cost,
      expectedInterest: 0,
      maturityDate: '',
    };
  }

  computePortfolioStats() {
    let totalCost = 0;
    let totalCurrentValue = 0;
    let totalProfit = 0;
    (this.personalData.investments || []).forEach((inv) => {
      if (inv.status === 'settled') return;
      const m = this.computeInvestmentMetrics(inv);
      totalCost += m.cost;
      totalCurrentValue += m.currentValue;
      totalProfit += m.profit;
    });
    const roiPct = totalCost > 0 ? (totalProfit / totalCost) * 100 : 0;
    return { totalCost, totalCurrentValue, totalProfit, roiPct };
  }

  computeFundLedgerStats() {
    const opening = Number(this.fundData.openingBalance) || 0;
    const totalReceipts = (this.fundData.fund_receipts || []).reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const totalExpenses = (this.fundData.fund_expenses || []).reduce((s, e) => s + (Number(e.amount) || 0), 0);
    const currentBalance = opening + totalReceipts - totalExpenses;
    return { opening, totalReceipts, totalExpenses, currentBalance };
  }

  // ==================== RENDER CHÍNH ====================
  render() {
    const root = document.getElementById('finance-module-root');
    if (!root) return;

    const isPersonal = this.activeMainTab === 'personal';

    root.innerHTML = `
      <div class="finance-toolbar">
        <div class="finance-subnav">
          <button type="button" class="finance-subtab-btn ${isPersonal ? 'active' : ''}" data-fin-tab="personal">
            <i class="fa-solid fa-user-lock"></i> 01. Chi tiêu Cá nhân
          </button>
          <button type="button" class="finance-subtab-btn ${!isPersonal ? 'active' : ''}" data-fin-tab="fund">
            <i class="fa-solid fa-building-columns"></i> 02. Quỹ chung Công ty / Dự án
          </button>
        </div>

        <div class="finance-sync-bar">
          <span class="finance-drive-badge" title="Thư mục đồng bộ tách biệt trên Google Drive">
            <i class="fa-brands fa-google-drive"></i>
            MAIO_Data/03_QuanLy_ChiTieu/${isPersonal ? '01_CaNhan' : '02_QuyChung'}
          </span>
          <button type="button" id="btn-fin-load-drive" class="button button-outline button-sm">
            <i class="fa-solid fa-cloud-arrow-down"></i> Tải từ Drive
          </button>
          <button type="button" id="btn-fin-sync-drive" class="button button-primary button-sm">
            <i class="fa-solid fa-cloud-arrow-up"></i> Đồng bộ Drive
          </button>
          <button type="button" id="btn-fin-reset-demo" class="button button-outline button-sm" title="Khôi phục dữ liệu mẫu để kiểm thử">
            <i class="fa-solid fa-rotate-left"></i> Dữ liệu mẫu
          </button>
        </div>
      </div>

      <div id="finance-tab-body"></div>
    `;

    root.querySelectorAll('.finance-subtab-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.activeMainTab = btn.getAttribute('data-fin-tab') || 'personal';
        this.render();
      });
    });

    root.querySelector('#btn-fin-sync-drive')?.addEventListener('click', () => this.syncToDrive());
    root.querySelector('#btn-fin-load-drive')?.addEventListener('click', () => this.loadFromDrive());
    root.querySelector('#btn-fin-reset-demo')?.addEventListener('click', () => {
      if (!confirm('Khôi phục lại dữ liệu mẫu mặc định cho mục Chi tiêu & Quỹ chung?')) return;
      this.personalData = this.createMockPersonalData();
      this.fundData = this.createMockFundData();
      this.selectedCampaignId = this.fundData.fund_campaigns[0]?.id || '';
      this.savePersonalLocal();
      this.saveFundLocal();
      this.render();
      this.showToast('Đã khôi phục dữ liệu mẫu!', 'success');
    });

    const bodyEl = root.querySelector('#finance-tab-body');
    if (isPersonal) {
      this.renderPersonalTab(bodyEl);
    } else {
      this.renderFundTab(bodyEl);
    }
  }

  // ==================== TAB 01: CHI TIÊU CÁ NHÂN ====================
  renderPersonalTab(container) {
    const isDaily = this.activePersonalArea === 'daily';
    container.innerHTML = `
      <div style="display: flex; gap: 8px; margin-bottom: 14px; flex-wrap: wrap;">
        <button type="button" class="button ${isDaily ? 'button-primary' : 'button-outline'} button-sm" data-p-area="daily">
          <i class="fa-solid fa-receipt"></i> Khu vực A: Thu Chi Hàng Ngày
        </button>
        <button type="button" class="button ${!isDaily ? 'button-primary' : 'button-outline'} button-sm" data-p-area="assets">
          <i class="fa-solid fa-chart-line"></i> Khu vực B: Tiền Gửi & Đầu Tư (Tài sản)
        </button>
      </div>
      <div id="personal-area-content"></div>
    `;

    container.querySelectorAll('[data-p-area]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.activePersonalArea = btn.getAttribute('data-p-area') || 'daily';
        this.renderPersonalTab(container);
      });
    });

    const areaEl = container.querySelector('#personal-area-content');
    if (isDaily) {
      this.renderPersonalDailyArea(areaEl);
    } else {
      this.renderPersonalAssetsArea(areaEl);
    }
  }

  renderPersonalDailyArea(container) {
    const stats = this.computePersonalStats();
    const cats = PERSONAL_CATEGORIES[this.txFormType] || PERSONAL_CATEGORIES.expense;
    const allCats = Array.from(new Set([...PERSONAL_CATEGORIES.expense, ...PERSONAL_CATEGORIES.income, ...PERSONAL_CATEGORIES.transfer]));

    const monthOpts = Array.from(
      new Set([todayIso().slice(0, 7), ...(this.personalData.transactions || []).map((t) => String(t.date || '').slice(0, 7)).filter(Boolean)])
    ).sort((a, b) => b.localeCompare(a));

    const filteredTxs = (this.personalData.transactions || [])
      .filter((tx) => {
        if (this.txFilter.month !== 'all' && !String(tx.date || '').startsWith(this.txFilter.month)) return false;
        if (this.txFilter.type !== 'all' && tx.type !== this.txFilter.type) return false;
        if (this.txFilter.category !== 'all' && tx.category !== this.txFilter.category) return false;
        if (this.txFilter.search) {
          const q = this.txFilter.search.toLowerCase();
          const hay = `${tx.category} ${tx.account} ${tx.toAccount || ''} ${tx.note || ''}`.toLowerCase();
          if (!hay.includes(q)) return false;
        }
        return true;
      })
      .sort((a, b) => String(b.date || '').localeCompare(String(a.date || '')));

    container.innerHTML = `
      <!-- KPI Cards -->
      <div class="finance-kpi-grid">
        <div class="finance-kpi-card kpi-green">
          <div class="finance-kpi-label"><span>Tổng Thu tháng này</span><i class="fa-solid fa-arrow-trend-up" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--success);">+${this.formatMoney(stats.monthIncome)}</div>
          <div class="finance-kpi-sub">Tháng ${todayIso().slice(5, 7)}/${todayIso().slice(0, 4)}</div>
        </div>
        <div class="finance-kpi-card kpi-red">
          <div class="finance-kpi-label"><span>Tổng Chi tháng này</span><i class="fa-solid fa-arrow-trend-down" style="color: var(--danger);"></i></div>
          <div class="finance-kpi-value" style="color: var(--danger);">-${this.formatMoney(stats.monthExpense)}</div>
          <div class="finance-kpi-sub">Chênh lệch Thu - Chi: <strong>${this.formatMoney(stats.monthIncome - stats.monthExpense)}</strong></div>
        </div>
        <div class="finance-kpi-card" style="grid-column: span 2;">
          <div class="finance-kpi-label"><span>Số dư hiện tại (Theo nguồn tiền)</span><i class="fa-solid fa-wallet" style="color: var(--primary);"></i></div>
          <div class="finance-kpi-value" style="color: var(--primary);">${this.formatMoney(stats.totalBalance)}</div>
          <div class="finance-wallet-pills">
            ${WALLETS.map((w) => `<span class="finance-wallet-pill">${w}: <strong>${this.formatMoney(stats.balances[w] || 0)}</strong></span>`).join('')}
          </div>
        </div>
      </div>

      <div class="finance-split-grid">
        <!-- Form nhập nhanh Thu / Chi / Chuyển ví -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-bolt" style="color: var(--primary);"></i> Nhập nhanh giao dịch</h3>
          </div>
          <form id="form-personal-tx">
            <div class="finance-form-grid">
              <div class="finance-form-group full">
                <label>Loại giao dịch</label>
                <div class="finance-type-switch">
                  <button type="button" class="finance-type-btn ${this.txFormType === 'expense' ? 'active' : ''}" data-type="expense">Chi tiêu</button>
                  <button type="button" class="finance-type-btn ${this.txFormType === 'income' ? 'active' : ''}" data-type="income">Thu nhập</button>
                  <button type="button" class="finance-type-btn ${this.txFormType === 'transfer' ? 'active' : ''}" data-type="transfer">Chuyển ví</button>
                </div>
              </div>

              <div class="finance-form-group">
                <label>Ngày giao dịch</label>
                <input type="date" id="tx-date" class="form-control" value="${todayIso()}" required>
              </div>
              <div class="finance-form-group">
                <label>Số tiền (VNĐ) *</label>
                <input type="text" id="tx-amount" class="form-control" placeholder="VD: 150.000" required style="font-weight: 700;">
              </div>

              <div class="finance-form-group">
                <label>Danh mục</label>
                <select id="tx-category" class="form-control">
                  ${cats.map((c) => `<option value="${this.escapeHtml(c)}">${this.escapeHtml(c)}</option>`).join('')}
                </select>
              </div>
              <div class="finance-form-group">
                <label>${this.txFormType === 'transfer' ? 'Từ nguồn tiền' : 'Nguồn tiền'}</label>
                <select id="tx-account" class="form-control">
                  ${WALLETS.map((w) => `<option value="${w}" ${w === 'Ngân hàng' ? 'selected' : ''}>${w}</option>`).join('')}
                </select>
              </div>

              ${this.txFormType === 'transfer' ? `
                <div class="finance-form-group full">
                  <label>Đến nguồn tiền nhận</label>
                  <select id="tx-to-account" class="form-control">
                    ${WALLETS.map((w) => `<option value="${w}" ${w === 'Tiền mặt' ? 'selected' : ''}>${w}</option>`).join('')}
                  </select>
                </div>
              ` : ''}

              <div class="finance-form-group full">
                <label>Ghi chú</label>
                <input type="text" id="tx-note" class="form-control" placeholder="Nhập mô tả chi tiết...">
              </div>

              <div class="finance-form-group full" style="margin-top: 4px;">
                <button type="submit" class="button button-primary" style="width: 100%; justify-content: center; font-weight: 700;">
                  <i class="fa-solid fa-plus"></i> Lưu giao dịch
                </button>
              </div>
            </div>
          </form>
        </div>

        <!-- Bảng lịch sử giao dịch -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-clock-rotate-left" style="color: var(--success);"></i> Lịch sử Thu / Chi (${filteredTxs.length})</h3>
          </div>

          <div class="finance-filter-bar">
            <select id="tx-filter-month" class="form-control" style="width: 135px;">
              <option value="all" ${this.txFilter.month === 'all' ? 'selected' : ''}>Tất cả các tháng</option>
              ${monthOpts.map((m) => `<option value="${m}" ${this.txFilter.month === m ? 'selected' : ''}>Tháng ${m.slice(5)}/${m.slice(0, 4)}</option>`).join('')}
            </select>
            <select id="tx-filter-type" class="form-control" style="width: 125px;">
              <option value="all" ${this.txFilter.type === 'all' ? 'selected' : ''}>Tất cả loại</option>
              <option value="income" ${this.txFilter.type === 'income' ? 'selected' : ''}>Thu nhập</option>
              <option value="expense" ${this.txFilter.type === 'expense' ? 'selected' : ''}>Chi tiêu</option>
              <option value="transfer" ${this.txFilter.type === 'transfer' ? 'selected' : ''}>Chuyển ví</option>
            </select>
            <select id="tx-filter-cat" class="form-control" style="width: 155px;">
              <option value="all" ${this.txFilter.category === 'all' ? 'selected' : ''}>Tất cả danh mục</option>
              ${allCats.map((c) => `<option value="${this.escapeHtml(c)}" ${this.txFilter.category === c ? 'selected' : ''}>${this.escapeHtml(c)}</option>`).join('')}
            </select>
            <input type="text" id="tx-filter-search" class="form-control" placeholder="Tìm ghi chú, nguồn..." value="${this.escapeHtml(this.txFilter.search)}" style="flex: 1; min-width: 140px;">
          </div>

          <div class="finance-table-wrap">
            <table class="finance-table">
              <thead>
                <tr>
                  <th>Ngày</th>
                  <th>Loại</th>
                  <th>Danh mục</th>
                  <th>Nguồn tiền</th>
                  <th>Ghi chú</th>
                  <th style="text-align: right;">Số tiền</th>
                  <th style="text-align: center; width: 60px;">Xóa</th>
                </tr>
              </thead>
              <tbody>
                ${filteredTxs.length === 0 ? `
                  <tr><td colspan="7" style="text-align: center; padding: 28px; color: var(--text-muted);">Không có giao dịch nào khớp bộ lọc.</td></tr>
                ` : filteredTxs.map((tx) => {
                  const badge = tx.type === 'income'
                    ? '<span class="fin-badge fin-badge-success">Thu</span>'
                    : tx.type === 'expense'
                      ? '<span class="fin-badge fin-badge-danger">Chi</span>'
                      : '<span class="fin-badge fin-badge-info">Chuyển ví</span>';
                  const amtColor = tx.type === 'income' ? 'var(--success)' : tx.type === 'expense' ? 'var(--danger)' : 'var(--primary)';
                  const sign = tx.type === 'income' ? '+' : tx.type === 'expense' ? '-' : '⇄ ';
                  const walletText = tx.type === 'transfer' ? `${tx.account} → ${tx.toAccount || ''}` : tx.account;
                  return `
                    <tr>
                      <td style="white-space: nowrap;">${this.formatDateVN(tx.date)}</td>
                      <td>${badge}</td>
                      <td><strong>${this.escapeHtml(tx.category)}</strong></td>
                      <td style="white-space: nowrap;">${this.escapeHtml(walletText)}</td>
                      <td style="color: var(--text-muted);">${this.escapeHtml(tx.note || '—')}</td>
                      <td style="text-align: right; font-weight: 700; color: ${amtColor}; white-space: nowrap;">${sign}${this.formatMoney(tx.amount)}</td>
                      <td style="text-align: center;">
                        <button type="button" class="button button-outline button-sm btn-del-tx" data-id="${tx.id}" style="padding: 2px 7px; color: var(--danger); border-color: transparent;" title="Xóa giao dịch">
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
      </div>
    `;

    // Bind events Khu vực A
    this.bindMoneyInput(container.querySelector('#tx-amount'));

    container.querySelectorAll('.finance-type-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.txFormType = btn.getAttribute('data-type') || 'expense';
        this.renderPersonalDailyArea(container);
      });
    });

    container.querySelector('#form-personal-tx')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const date = container.querySelector('#tx-date')?.value || todayIso();
      const amount = this.parseFormattedNumber(container.querySelector('#tx-amount')?.value);
      const category = container.querySelector('#tx-category')?.value || 'Khác';
      const account = container.querySelector('#tx-account')?.value || 'Ngân hàng';
      const toAccount = container.querySelector('#tx-to-account')?.value || '';
      const note = container.querySelector('#tx-note')?.value?.trim() || '';

      if (amount <= 0) {
        this.showToast('Vui lòng nhập số tiền hợp lệ lớn hơn 0.', 'error');
        return;
      }
      if (this.txFormType === 'transfer' && account === toAccount) {
        this.showToast('Nguồn tiền chuyển và nguồn tiền nhận không được trùng nhau.', 'error');
        return;
      }

      this.personalData.transactions.unshift({
        id: `TX-${Date.now()}`,
        type: this.txFormType,
        date,
        amount,
        category,
        account,
        toAccount: this.txFormType === 'transfer' ? toAccount : '',
        note,
      });
      this.savePersonalLocal();
      this.renderPersonalDailyArea(container);
      this.showToast('Đã lưu giao dịch thành công!', 'success');
    });

    container.querySelector('#tx-filter-month')?.addEventListener('change', (e) => {
      this.txFilter.month = e.target.value;
      this.renderPersonalDailyArea(container);
    });
    container.querySelector('#tx-filter-type')?.addEventListener('change', (e) => {
      this.txFilter.type = e.target.value;
      this.renderPersonalDailyArea(container);
    });
    container.querySelector('#tx-filter-cat')?.addEventListener('change', (e) => {
      this.txFilter.category = e.target.value;
      this.renderPersonalDailyArea(container);
    });
    container.querySelector('#tx-filter-search')?.addEventListener('input', (e) => {
      this.txFilter.search = e.target.value || '';
      this.renderPersonalDailyArea(container);
    });

    container.querySelectorAll('.btn-del-tx').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        this.personalData.transactions = this.personalData.transactions.filter((t) => t.id !== id);
        this.savePersonalLocal();
        this.renderPersonalDailyArea(container);
        this.showToast('Đã xóa giao dịch.', 'info');
      });
    });
  }

  // ==================== KHU VỰC B: TIỀN GỬI & ĐẦU TƯ ====================
  renderPersonalAssetsArea(container) {
    const pStats = this.computePortfolioStats();
    const assets = this.personalData.investments || [];
    const activeAssets = assets.filter((a) => a.status !== 'settled');
    const settledAssets = assets.filter((a) => a.status === 'settled');

    container.innerHTML = `
      <div class="finance-kpi-grid">
        <div class="finance-kpi-card">
          <div class="finance-kpi-label"><span>Tổng vốn đầu tư (Đang giữ)</span><i class="fa-solid fa-coins" style="color: var(--primary);"></i></div>
          <div class="finance-kpi-value">${this.formatMoney(pStats.totalCost)}</div>
          <div class="finance-kpi-sub">${activeAssets.length} khoản đầu tư đang hoạt động</div>
        </div>
        <div class="finance-kpi-card kpi-green">
          <div class="finance-kpi-label"><span>Giá trị hiện tại</span><i class="fa-solid fa-sack-dollar" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--primary);">${this.formatMoney(pStats.totalCurrentValue)}</div>
          <div class="finance-kpi-sub">Bao gồm lãi tiết kiệm tạm tính & thị giá</div>
        </div>
        <div class="finance-kpi-card ${pStats.totalProfit >= 0 ? 'kpi-green' : 'kpi-red'}">
          <div class="finance-kpi-label"><span>Lãi / Lỗ dự kiến</span><i class="fa-solid fa-percent"></i></div>
          <div class="finance-kpi-value" style="color: ${pStats.totalProfit >= 0 ? 'var(--success)' : 'var(--danger)'};">
            ${pStats.totalProfit >= 0 ? '+' : ''}${this.formatMoney(pStats.totalProfit)}
          </div>
          <div class="finance-kpi-sub">Hiệu suất: <strong>${pStats.roiPct >= 0 ? '+' : ''}${pStats.roiPct.toFixed(2)}%</strong></div>
        </div>
      </div>

      <div class="finance-split-grid">
        <!-- Form thêm tài sản -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-plus-circle" style="color: var(--primary);"></i> Thêm Tiền gửi / Đầu tư</h3>
          </div>
          <form id="form-asset-add">
            <div class="finance-form-grid">
              <div class="finance-form-group full">
                <label>Loại tài sản</label>
                <select id="asset-type" class="form-control">
                  <option value="savings" ${this.assetFormType === 'savings' ? 'selected' : ''}>Tiền gửi tiết kiệm</option>
                  <option value="stock" ${this.assetFormType === 'stock' ? 'selected' : ''}>Cổ phiếu</option>
                  <option value="crypto" ${this.assetFormType === 'crypto' ? 'selected' : ''}>Crypto (Coin)</option>
                </select>
              </div>

              ${this.assetFormType === 'savings' ? `
                <div class="finance-form-group full">
                  <label>Ngân hàng / Tên sổ *</label>
                  <input type="text" id="sav-bank" class="form-control" placeholder="VD: Vietcombank, Techcombank..." required>
                </div>
                <div class="finance-form-group">
                  <label>Số tiền gốc (VNĐ) *</label>
                  <input type="text" id="sav-principal" class="form-control" placeholder="50.000.000" required>
                </div>
                <div class="finance-form-group">
                  <label>Kỳ hạn (tháng) *</label>
                  <input type="number" id="sav-term" class="form-control" value="6" min="1" max="120" required>
                </div>
                <div class="finance-form-group">
                  <label>Lãi suất (%/năm) *</label>
                  <input type="number" id="sav-rate" class="form-control" value="5.5" step="0.1" min="0" required>
                </div>
                <div class="finance-form-group">
                  <label>Ngày gửi *</label>
                  <input type="date" id="sav-date" class="form-control" value="${todayIso()}" required>
                </div>
                <div class="finance-form-group full">
                  <div class="finance-calc-preview" id="sav-preview">
                    <div>Ngày đáo hạn dự kiến: <strong id="sav-mat-date">—</strong></div>
                    <div>Tiền lãi dự kiến cuối kỳ: <strong id="sav-exp-interest" style="color: var(--success);">0 đ</strong></div>
                  </div>
                </div>
              ` : `
                <div class="finance-form-group">
                  <label>Mã ${this.assetFormType === 'stock' ? 'Cổ phiếu' : 'Coin'} *</label>
                  <input type="text" id="mkt-symbol" class="form-control" placeholder="${this.assetFormType === 'stock' ? 'VD: FPT, VCB...' : 'VD: BTC, ETH...'}" required style="text-transform: uppercase;">
                </div>
                <div class="finance-form-group">
                  <label>Loại lệnh</label>
                  <select id="mkt-side" class="form-control">
                    <option value="buy">Mua (Buy)</option>
                    <option value="sell">Bán chốt bớt (Sell)</option>
                  </select>
                </div>
                <div class="finance-form-group">
                  <label>Số lượng *</label>
                  <input type="number" id="mkt-qty" class="form-control" step="any" min="0.000001" placeholder="VD: 1000" required>
                </div>
                <div class="finance-form-group">
                  <label>Giá khớp (VNĐ) *</label>
                  <input type="text" id="mkt-price" class="form-control" placeholder="VD: 135.000" required>
                </div>
                <div class="finance-form-group">
                  <label>Phí giao dịch (VNĐ)</label>
                  <input type="text" id="mkt-fee" class="form-control" placeholder="0" value="0">
                </div>
                <div class="finance-form-group">
                  <label>Sàn / Công ty CK</label>
                  <input type="text" id="mkt-broker" class="form-control" placeholder="TCBS, Binance...">
                </div>
                <div class="finance-form-group full">
                  <div class="finance-calc-preview" id="mkt-preview">
                    <div>Tổng giá trị lệnh (gồm phí): <strong id="mkt-total-val" style="color: var(--primary);">0 đ</strong></div>
                  </div>
                </div>
              `}

              <div class="finance-form-group full">
                <label>Ghi chú</label>
                <input type="text" id="asset-note" class="form-control" placeholder="Ghi chú thêm...">
              </div>

              <div class="finance-form-group full" style="margin-top: 4px;">
                <button type="submit" class="button button-primary" style="width: 100%; justify-content: center; font-weight: 700;">
                  <i class="fa-solid fa-check"></i> Ghi nhận tài sản
                </button>
              </div>
            </div>
          </form>
        </div>

        <!-- Danh mục tài sản đang nắm giữ -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-briefcase" style="color: var(--success);"></i> Danh mục Tài sản đang nắm giữ (${activeAssets.length})</h3>
          </div>
          <div class="finance-table-wrap">
            <table class="finance-table">
              <thead>
                <tr>
                  <th>Loại / Tên tài sản</th>
                  <th>Thông số</th>
                  <th style="text-align: right;">Giá vốn</th>
                  <th style="text-align: right;">Giá trị hiện tại</th>
                  <th style="text-align: right;">Lãi / Lỗ dự kiến</th>
                  <th style="text-align: center;">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                ${activeAssets.length === 0 ? `
                  <tr><td colspan="6" style="text-align: center; padding: 26px; color: var(--text-muted);">Chưa có tài sản nào đang nắm giữ.</td></tr>
                ` : activeAssets.map((inv) => {
                  const m = this.computeInvestmentMetrics(inv);
                  const typeBadge = inv.assetType === 'savings'
                    ? '<span class="fin-badge fin-badge-info">Tiết kiệm</span>'
                    : inv.assetType === 'stock'
                      ? '<span class="fin-badge fin-badge-success">Cổ phiếu</span>'
                      : '<span class="fin-badge fin-badge-warning">Crypto</span>';
                  const detailInfo = inv.assetType === 'savings'
                    ? `${inv.termMonths} tháng • ${inv.interestRate}%/năm<br><span style="color: var(--text-muted); font-size: 0.72rem;">Đáo hạn: ${this.formatDateVN(m.maturityDate)}</span>`
                    : `SL: <strong>${inv.quantity}</strong> • TB: ${this.formatMoney(inv.avgPrice)}<br><span style="color: var(--text-muted); font-size: 0.72rem;">Thị giá: ${this.formatMoney(inv.currentPrice)}</span>`;
                  const profitColor = m.profit >= 0 ? 'var(--success)' : 'var(--danger)';
                  return `
                    <tr>
                      <td>
                        ${typeBadge}
                        <div style="font-weight: 700; margin-top: 3px;">${this.escapeHtml(inv.name || inv.symbol)}</div>
                        <div style="font-size: 0.72rem; color: var(--text-muted);">${this.escapeHtml(inv.bankName || '')}</div>
                      </td>
                      <td>${detailInfo}</td>
                      <td style="text-align: right; white-space: nowrap;">${this.formatMoney(m.cost)}</td>
                      <td style="text-align: right; font-weight: 700; white-space: nowrap;">${this.formatMoney(m.currentValue)}</td>
                      <td style="text-align: right; font-weight: 700; color: ${profitColor}; white-space: nowrap;">
                        ${m.profit >= 0 ? '+' : ''}${this.formatMoney(m.profit)}
                      </td>
                      <td style="text-align: center; white-space: nowrap;">
                        ${inv.assetType !== 'savings' ? `
                          <button type="button" class="button button-outline button-sm btn-upd-price" data-id="${inv.id}" title="Cập nhật giá thị trường">
                            <i class="fa-solid fa-pen"></i> Giá
                          </button>
                        ` : ''}
                        <button type="button" class="button button-primary button-sm btn-settle-asset" data-id="${inv.id}" style="background: var(--success); border-color: var(--success);">
                          Tất toán
                        </button>
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>

          ${settledAssets.length > 0 ? `
            <div style="margin-top: 16px;">
              <div style="font-size: 0.82rem; font-weight: 700; color: var(--text-muted); margin-bottom: 8px;">Đã tất toán / Chốt lời (${settledAssets.length})</div>
              <div class="finance-table-wrap">
                <table class="finance-table">
                  <thead>
                    <tr>
                      <th>Tài sản</th>
                      <th>Ngày tất toán</th>
                      <th style="text-align: right;">Vốn gốc</th>
                      <th style="text-align: right;">Thực thu</th>
                      <th style="text-align: right;">Lãi/Lỗ thực tế</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${settledAssets.map((inv) => {
                      const m = this.computeInvestmentMetrics(inv);
                      const pColor = m.profit >= 0 ? 'var(--success)' : 'var(--danger)';
                      return `
                        <tr>
                          <td><strong>${this.escapeHtml(inv.name || inv.symbol)}</strong></td>
                          <td>${this.formatDateVN(inv.settledDate)}</td>
                          <td style="text-align: right;">${this.formatMoney(m.cost)}</td>
                          <td style="text-align: right; font-weight: 700;">${this.formatMoney(m.currentValue)}</td>
                          <td style="text-align: right; font-weight: 700; color: ${pColor};">${m.profit >= 0 ? '+' : ''}${this.formatMoney(m.profit)}</td>
                        </tr>
                      `;
                    }).join('')}
                  </tbody>
                </table>
              </div>
            </div>
          ` : ''}
        </div>
      </div>
    `;

    // Bind events Khu vực B
    container.querySelector('#asset-type')?.addEventListener('change', (e) => {
      this.assetFormType = e.target.value;
      this.renderPersonalAssetsArea(container);
    });

    if (this.assetFormType === 'savings') {
      const pEl = container.querySelector('#sav-principal');
      const tEl = container.querySelector('#sav-term');
      const rEl = container.querySelector('#sav-rate');
      const dEl = container.querySelector('#sav-date');
      this.bindMoneyInput(pEl);

      const updateSavPreview = () => {
        const p = this.parseFormattedNumber(pEl?.value);
        const term = Number(tEl?.value) || 0;
        const rate = Number(rEl?.value) || 0;
        const start = dEl?.value || '';
        const mat = addMonthsIso(start, term);
        const interest = Math.round(p * (rate / 100) * (term / 12));
        const matEl = container.querySelector('#sav-mat-date');
        const intEl = container.querySelector('#sav-exp-interest');
        if (matEl) matEl.textContent = mat ? this.formatDateVN(mat) : '—';
        if (intEl) intEl.textContent = this.formatMoney(interest);
      };
      [pEl, tEl, rEl, dEl].forEach((el) => el?.addEventListener('input', updateSavPreview));
      updateSavPreview();
    } else {
      const qEl = container.querySelector('#mkt-qty');
      const prEl = container.querySelector('#mkt-price');
      const fEl = container.querySelector('#mkt-fee');
      this.bindMoneyInput(prEl);
      this.bindMoneyInput(fEl);

      const updateMktPreview = () => {
        const q = Number(qEl?.value) || 0;
        const pr = this.parseFormattedNumber(prEl?.value);
        const fee = this.parseFormattedNumber(fEl?.value);
        const totEl = container.querySelector('#mkt-total-val');
        if (totEl) totEl.textContent = this.formatMoney(q * pr + fee);
      };
      [qEl, prEl, fEl].forEach((el) => el?.addEventListener('input', updateMktPreview));
    }

    container.querySelector('#form-asset-add')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const note = container.querySelector('#asset-note')?.value?.trim() || '';

      if (this.assetFormType === 'savings') {
        const bankName = container.querySelector('#sav-bank')?.value?.trim() || 'Ngân hàng';
        const principal = this.parseFormattedNumber(container.querySelector('#sav-principal')?.value);
        const termMonths = Number(container.querySelector('#sav-term')?.value) || 1;
        const interestRate = Number(container.querySelector('#sav-rate')?.value) || 0;
        const startDate = container.querySelector('#sav-date')?.value || todayIso();

        if (principal <= 0) {
          this.showToast('Vui lòng nhập số tiền gốc hợp lệ.', 'error');
          return;
        }
        this.personalData.investments.unshift({
          id: `INV-${Date.now()}`,
          assetType: 'savings',
          name: `Tiết kiệm ${bankName} ${termMonths}T`,
          bankName,
          symbol: `${bankName}-${termMonths}M`,
          principal,
          termMonths,
          interestRate,
          startDate,
          maturityDate: addMonthsIso(startDate, termMonths),
          quantity: 1,
          avgPrice: principal,
          currentPrice: principal,
          fee: 0,
          status: 'active',
          note,
        });
      } else {
        const symbol = (container.querySelector('#mkt-symbol')?.value || '').trim().toUpperCase();
        const side = container.querySelector('#mkt-side')?.value || 'buy';
        const qty = Number(container.querySelector('#mkt-qty')?.value) || 0;
        const price = this.parseFormattedNumber(container.querySelector('#mkt-price')?.value);
        const fee = this.parseFormattedNumber(container.querySelector('#mkt-fee')?.value);
        const broker = container.querySelector('#mkt-broker')?.value?.trim() || '';

        if (!symbol || qty <= 0 || price <= 0) {
          this.showToast('Vui lòng nhập đầy đủ Mã, Số lượng và Giá khớp.', 'error');
          return;
        }

        const existing = this.personalData.investments.find(
          (it) => it.status === 'active' && it.assetType === this.assetFormType && it.symbol === symbol
        );
        if (existing) {
          if (side === 'buy') {
            const oldTotal = existing.quantity * existing.avgPrice;
            const newTotal = qty * price + fee;
            const totalQty = existing.quantity + qty;
            existing.avgPrice = Math.round((oldTotal + newTotal) / totalQty);
            existing.quantity = totalQty;
            existing.currentPrice = price;
            existing.principal = Math.round(existing.quantity * existing.avgPrice);
          } else {
            existing.quantity = Math.max(0, existing.quantity - qty);
            existing.currentPrice = price;
            if (existing.quantity === 0) {
              existing.status = 'settled';
              existing.settledDate = todayIso();
              existing.settledAmount = Math.round(qty * price - fee);
            }
          }
        } else {
          this.personalData.investments.unshift({
            id: `INV-${Date.now()}`,
            assetType: this.assetFormType,
            name: `${this.assetFormType === 'stock' ? 'Cổ phiếu' : 'Coin'} ${symbol}`,
            bankName: broker,
            symbol,
            principal: Math.round(qty * price + fee),
            termMonths: 0,
            interestRate: 0,
            startDate: todayIso(),
            maturityDate: '',
            quantity: qty,
            avgPrice: price,
            currentPrice: price,
            fee,
            status: 'active',
            note,
          });
        }
      }

      this.savePersonalLocal();
      this.renderPersonalAssetsArea(container);
      this.showToast('Đã cập nhật danh mục tài sản!', 'success');
    });

    container.querySelectorAll('.btn-upd-price').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        const inv = this.personalData.investments.find((x) => x.id === id);
        if (!inv) return;
        const valStr = prompt(`Nhập giá thị trường hiện tại (VNĐ) cho ${inv.symbol}:`, String(inv.currentPrice || inv.avgPrice));
        if (valStr === null) return;
        const nextPrice = this.parseFormattedNumber(valStr);
        if (nextPrice > 0) {
          inv.currentPrice = nextPrice;
          this.savePersonalLocal();
          this.renderPersonalAssetsArea(container);
          this.showToast(`Đã cập nhật thị giá ${inv.symbol}!`, 'success');
        }
      });
    });

    container.querySelectorAll('.btn-settle-asset').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        const inv = this.personalData.investments.find((x) => x.id === id);
        if (!inv) return;
        const m = this.computeInvestmentMetrics(inv);
        const suggested = inv.assetType === 'savings' ? inv.principal + m.expectedInterest : m.currentValue;
        const valStr = prompt(`Tất toán / Chốt lời "${inv.name || inv.symbol}".\nNhập tổng số tiền thực nhận (VNĐ):`, String(suggested));
        if (valStr === null) return;
        const settledAmount = this.parseFormattedNumber(valStr);
        inv.status = 'settled';
        inv.settledAmount = settledAmount;
        inv.settledDate = todayIso();
        this.savePersonalLocal();
        this.renderPersonalAssetsArea(container);
        this.showToast('Đã tất toán tài sản thành công!', 'success');
      });
    });
  }

  // ==================== TAB 02: QUỸ CHUNG CÔNG TY / DỰ ÁN ====================
  renderFundTab(container) {
    const ledger = this.computeFundLedgerStats();
    const campaigns = this.fundData.fund_campaigns || [];
    if (!campaigns.some((c) => c.id === this.selectedCampaignId)) {
      this.selectedCampaignId = campaigns[0]?.id || '';
    }
    const activeCampaign = campaigns.find((c) => c.id === this.selectedCampaignId) || null;
    const expenses = (this.fundData.fund_expenses || [])
      .filter((ex) => {
        if (!this.fundExpenseSearch) return true;
        const q = this.fundExpenseSearch.toLowerCase();
        return `${ex.voucherNo} ${ex.content} ${ex.receiver} ${ex.category || ''}`.toLowerCase().includes(q);
      })
      .sort((a, b) => String(b.date || '').localeCompare(String(a.date || '')));

    container.innerHTML = `
      <!-- Chức năng 3 (Tổng hợp Sổ Quỹ): Tồn đầu kỳ + Thu - Chi = Tồn hiện tại -->
      <div class="finance-kpi-grid">
        <div class="finance-kpi-card">
          <div class="finance-kpi-label">
            <span>Tồn quỹ đầu kỳ</span>
            <button type="button" id="btn-edit-opening-bal" class="button button-outline button-sm" style="padding: 1px 7px; font-size: 0.68rem;">Sửa</button>
          </div>
          <div class="finance-kpi-value">${this.formatMoney(ledger.opening)}</div>
          <div class="finance-kpi-sub">Số dư chuyển từ kỳ trước</div>
        </div>
        <div class="finance-kpi-card kpi-green">
          <div class="finance-kpi-label"><span>(+) Tổng thu quỹ</span><i class="fa-solid fa-circle-plus" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--success);">+${this.formatMoney(ledger.totalReceipts)}</div>
          <div class="finance-kpi-sub">${(this.fundData.fund_receipts || []).length} phiếu thu đã ghi nhận</div>
        </div>
        <div class="finance-kpi-card kpi-red">
          <div class="finance-kpi-label"><span>(-) Tổng chi quỹ</span><i class="fa-solid fa-circle-minus" style="color: var(--danger);"></i></div>
          <div class="finance-kpi-value" style="color: var(--danger);">-${this.formatMoney(ledger.totalExpenses)}</div>
          <div class="finance-kpi-sub">${(this.fundData.fund_expenses || []).length} phiếu chi quỹ</div>
        </div>
        <div class="finance-kpi-card kpi-green" style="background: linear-gradient(135deg, var(--bg-card) 0%, var(--success-subtle) 100%);">
          <div class="finance-kpi-label"><span>TỒN QUỸ THỰC TẾ HIỆN TẠI</span><i class="fa-solid fa-vault" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--success); font-size: 1.42rem;">${this.formatMoney(ledger.currentBalance)}</div>
          <div class="finance-kpi-sub">Đầu kỳ + Tổng thu - Tổng chi</div>
        </div>
      </div>

      <!-- Chức năng 1 & 2: Đợt thu quỹ & Chi tiết thành viên / Xuất Phiếu thu -->
      <div class="finance-split-grid" style="margin-bottom: 16px;">
        <!-- Cột trái: Danh sách Đợt thu & Nút tạo đợt thu -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-bullhorn" style="color: var(--primary);"></i> Các Đợt Thu Quỹ (${campaigns.length})</h3>
            <button type="button" id="btn-open-new-campaign" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Tạo đợt thu
            </button>
          </div>
          <div style="display: flex; flex-direction: column; gap: 10px;">
            ${campaigns.length === 0 ? `
              <div style="text-align: center; padding: 24px; color: var(--text-muted); font-size: 0.82rem;">Chưa có đợt thu nào. Hãy bấm <strong>Tạo đợt thu</strong>.</div>
            ` : campaigns.map((cmp) => {
              const members = cmp.members || [];
              const expectedTotal = members.length * (Number(cmp.amountPerPerson) || 0);
              const cmpReceipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === cmp.id);
              const collectedTotal = cmpReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
              const paidMembersCount = members.filter((mName) => {
                const paid = cmpReceipts.filter((r) => r.memberName === mName).reduce((s, r) => s + (Number(r.amount) || 0), 0);
                return paid >= (Number(cmp.amountPerPerson) || 0);
              }).length;
              const pct = expectedTotal > 0 ? Math.min(100, Math.round((collectedTotal / expectedTotal) * 100)) : 0;
              const isAct = cmp.id === this.selectedCampaignId;

              return `
                <div class="fund-campaign-card ${isAct ? 'active' : ''}" data-cmp-id="${cmp.id}">
                  <div style="display: flex; justify-content: space-between; align-items: flex-start; gap: 8px;">
                    <strong style="font-size: 0.86rem; color: var(--text-main);">${this.escapeHtml(cmp.name)}</strong>
                    <span class="fin-badge fin-badge-info">${pct}%</span>
                  </div>
                  <div style="font-size: 0.74rem; color: var(--text-muted); margin-top: 3px;">
                    Định mức: <strong>${this.formatMoney(cmp.amountPerPerson)}</strong>/người • Hạn: ${this.formatDateVN(cmp.dueDate)}
                  </div>
                  <div class="fund-progress-track">
                    <div class="fund-progress-fill" style="width: ${pct}%;"></div>
                  </div>
                  <div style="display: flex; justify-content: space-between; font-size: 0.74rem;">
                    <span>Đã nộp đủ: <strong>${paidMembersCount}/${members.length}</strong> người</span>
                    <strong style="color: var(--success);">${this.formatMoney(collectedTotal)} / ${this.formatMoney(expectedTotal)}</strong>
                  </div>
                </div>
              `;
            }).join('')}
          </div>
        </div>

        <!-- Cột phải: Danh sách thành viên của Đợt thu đang chọn -->
        <div class="finance-card">
          ${activeCampaign ? this.renderCampaignMembersPanel(activeCampaign) : `
            <div style="padding: 40px; text-align: center; color: var(--text-muted);">Hãy chọn một đợt thu quỹ bên trái để theo dõi danh sách đóng góp và xuất Phiếu Thu.</div>
          `}
        </div>
      </div>

      <!-- Chức năng 3: Quản lý Chi Quỹ & Lập Phiếu Chi -->
      <div class="finance-split-grid">
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-file-invoice-dollar" style="color: var(--danger);"></i> Lập Phiếu Chi Quỹ Chung</h3>
          </div>
          <form id="form-fund-expense">
            <div class="finance-form-grid">
              <div class="finance-form-group full">
                <label>Nội dung chi *</label>
                <input type="text" id="fexp-content" class="form-control" placeholder="VD: Mua nước uống, liên hoan dự án..." required>
              </div>
              <div class="finance-form-group">
                <label>Số tiền chi (VNĐ) *</label>
                <input type="text" id="fexp-amount" class="form-control" placeholder="500.000" required style="font-weight: 700;">
              </div>
              <div class="finance-form-group">
                <label>Ngày chi *</label>
                <input type="date" id="fexp-date" class="form-control" value="${todayIso()}" required>
              </div>
              <div class="finance-form-group">
                <label>Người nhận tiền *</label>
                <input type="text" id="fexp-receiver" class="form-control" placeholder="Họ tên người nhận" required>
              </div>
              <div class="finance-form-group">
                <label>Hạng mục chi</label>
                <select id="fexp-cat" class="form-control">
                  ${FUND_EXPENSE_CATEGORIES.map((c) => `<option value="${this.escapeHtml(c)}">${this.escapeHtml(c)}</option>`).join('')}
                </select>
              </div>
              <div class="finance-form-group full">
                <label>Ghi chú / Chứng từ đính kèm</label>
                <input type="text" id="fexp-note" class="form-control" placeholder="Số hóa đơn, ghi chú...">
              </div>
              <div class="finance-form-group full" style="margin-top: 4px;">
                <button type="submit" class="button button-primary" style="width: 100%; justify-content: center; background: #dc2626; border-color: #dc2626; font-weight: 700;">
                  <i class="fa-solid fa-minus-circle"></i> Lập Phiếu Chi
                </button>
              </div>
            </div>
          </form>
        </div>

        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-list-check" style="color: var(--primary);"></i> Sổ Nhật Ký Chi Quỹ (${expenses.length})</h3>
            <input type="text" id="fexp-search" class="form-control" placeholder="Tìm phiếu chi, người nhận..." value="${this.escapeHtml(this.fundExpenseSearch)}" style="width: 220px; height: 30px; font-size: 0.78rem;">
          </div>
          <div class="finance-table-wrap">
            <table class="finance-table">
              <thead>
                <tr>
                  <th>Số phiếu</th>
                  <th>Ngày chi</th>
                  <th>Nội dung chi</th>
                  <th>Người nhận</th>
                  <th style="text-align: right;">Số tiền</th>
                  <th style="text-align: center; width: 54px;">Xóa</th>
                </tr>
              </thead>
              <tbody>
                ${expenses.length === 0 ? `
                  <tr><td colspan="6" style="text-align: center; padding: 24px; color: var(--text-muted);">Chưa có phiếu chi nào.</td></tr>
                ` : expenses.map((ex) => `
                  <tr>
                    <td><span class="fin-badge fin-badge-muted">${this.escapeHtml(ex.voucherNo)}</span></td>
                    <td style="white-space: nowrap;">${this.formatDateVN(ex.date)}</td>
                    <td>
                      <strong>${this.escapeHtml(ex.content)}</strong>
                      ${ex.note ? `<div style="font-size: 0.72rem; color: var(--text-muted);">${this.escapeHtml(ex.note)}</div>` : ''}
                    </td>
                    <td>${this.escapeHtml(ex.receiver)}</td>
                    <td style="text-align: right; font-weight: 700; color: var(--danger); white-space: nowrap;">-${this.formatMoney(ex.amount)}</td>
                    <td style="text-align: center;">
                      <button type="button" class="button button-outline button-sm btn-del-fexp" data-id="${ex.id}" style="padding: 2px 7px; color: var(--danger); border-color: transparent;">
                        <i class="fa-solid fa-trash"></i>
                      </button>
                    </td>
                  </tr>
                `).join('')}
              </tbody>
            </table>
          </div>
        </div>
      </div>
    `;

    // Bind events Tab 02
    container.querySelector('#btn-edit-opening-bal')?.addEventListener('click', () => {
      const val = prompt('Nhập số dư Tồn quỹ đầu kỳ (VNĐ):', String(this.fundData.openingBalance || 0));
      if (val === null) return;
      this.fundData.openingBalance = this.parseFormattedNumber(val);
      this.saveFundLocal();
      this.renderFundTab(container);
      this.showToast('Đã cập nhật Tồn quỹ đầu kỳ!', 'success');
    });

    container.querySelectorAll('.fund-campaign-card').forEach((card) => {
      card.addEventListener('click', () => {
        this.selectedCampaignId = card.getAttribute('data-cmp-id') || '';
        this.renderFundTab(container);
      });
    });

    container.querySelector('#btn-open-new-campaign')?.addEventListener('click', () => this.openCreateCampaignModal(container));

    // Bind events cho bảng thành viên đợt thu
    container.querySelectorAll('.btn-record-receipt').forEach((btn) => {
      btn.addEventListener('click', () => {
        const memberName = btn.getAttribute('data-member') || '';
        const remaining = Number(btn.getAttribute('data-remaining') || 0);
        if (activeCampaign) {
          this.openRecordReceiptModal(activeCampaign, memberName, remaining, container);
        }
      });
    });

    container.querySelectorAll('.btn-print-receipt').forEach((btn) => {
      btn.addEventListener('click', () => {
        const receiptId = btn.getAttribute('data-receipt-id') || '';
        const rec = (this.fundData.fund_receipts || []).find((r) => r.id === receiptId);
        if (rec) this.openReceiptPreviewModal(rec, activeCampaign);
      });
    });

    // Bind form Phiếu Chi
    this.bindMoneyInput(container.querySelector('#fexp-amount'));
    container.querySelector('#form-fund-expense')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const content = container.querySelector('#fexp-content')?.value?.trim() || '';
      const amount = this.parseFormattedNumber(container.querySelector('#fexp-amount')?.value);
      const date = container.querySelector('#fexp-date')?.value || todayIso();
      const receiver = container.querySelector('#fexp-receiver')?.value?.trim() || '';
      const category = container.querySelector('#fexp-cat')?.value || 'Chi khác';
      const note = container.querySelector('#fexp-note')?.value?.trim() || '';

      if (!content || amount <= 0 || !receiver) {
        this.showToast('Vui lòng nhập đầy đủ Nội dung, Số tiền và Người nhận.', 'error');
        return;
      }

      const nextNum = (this.fundData.fund_expenses || []).length + 1;
      const voucherNo = `PC-${new Date().getFullYear()}-${String(nextNum).padStart(3, '0')}`;
      this.fundData.fund_expenses.unshift({
        id: `EXP-${Date.now()}`,
        voucherNo,
        content,
        amount,
        receiver,
        date,
        category,
        note,
      });
      this.saveFundLocal();
      this.renderFundTab(container);
      this.showToast(`Đã lập ${voucherNo} thành công!`, 'success');
    });

    container.querySelector('#fexp-search')?.addEventListener('input', (e) => {
      this.fundExpenseSearch = e.target.value || '';
      this.renderFundTab(container);
    });

    container.querySelectorAll('.btn-del-fexp').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        this.fundData.fund_expenses = this.fundData.fund_expenses.filter((x) => x.id !== id);
        this.saveFundLocal();
        this.renderFundTab(container);
        this.showToast('Đã xóa phiếu chi.', 'info');
      });
    });
  }

  renderCampaignMembersPanel(campaign) {
    const quota = Number(campaign.amountPerPerson) || 0;
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);
    const members = campaign.members || [];

    return `
      <div class="finance-card-header">
        <div>
          <h3 class="finance-card-title"><i class="fa-solid fa-users" style="color: var(--success);"></i> ${this.escapeHtml(campaign.name)}</h3>
          <div style="font-size: 0.75rem; color: var(--text-muted); margin-top: 2px;">
            Định mức: <strong>${this.formatMoney(quota)}</strong>/người • Hạn nộp: ${this.formatDateVN(campaign.dueDate)}
          </div>
        </div>
      </div>

      <div class="finance-table-wrap">
        <table class="finance-table">
          <thead>
            <tr>
              <th>Thành viên</th>
              <th>Trạng thái</th>
              <th style="text-align: right;">Đã nộp</th>
              <th style="text-align: right;">Còn thiếu</th>
              <th>Ngày / PT</th>
              <th style="text-align: center;">Thao tác</th>
            </tr>
          </thead>
          <tbody>
            ${members.map((mName) => {
              const mReceipts = receipts.filter((r) => r.memberName === mName);
              const paid = mReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
              const remaining = Math.max(0, quota - paid);
              const lastReceipt = mReceipts[mReceipts.length - 1] || null;

              let statusBadge = '<span class="fin-badge fin-badge-danger">Chưa nộp</span>';
              if (paid >= quota && quota > 0) {
                statusBadge = '<span class="fin-badge fin-badge-success">Đã nộp</span>';
              } else if (paid > 0) {
                statusBadge = '<span class="fin-badge fin-badge-warning">Nộp thiếu</span>';
              }

              return `
                <tr>
                  <td><strong>${this.escapeHtml(mName)}</strong></td>
                  <td>${statusBadge}</td>
                  <td style="text-align: right; font-weight: 700; color: var(--success); white-space: nowrap;">${this.formatMoney(paid)}</td>
                  <td style="text-align: right; font-weight: 700; color: ${remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; white-space: nowrap;">${this.formatMoney(remaining)}</td>
                  <td style="font-size: 0.75rem; white-space: nowrap;">
                    ${lastReceipt ? `${this.formatDateVN(lastReceipt.paidDate)} • ${this.escapeHtml(lastReceipt.method)}` : '—'}
                  </td>
                  <td style="text-align: center; white-space: nowrap;">
                    ${remaining > 0 ? `
                      <button type="button" class="button button-primary button-sm btn-record-receipt" data-member="${this.escapeHtml(mName)}" data-remaining="${remaining}">
                        <i class="fa-solid fa-hand-holding-dollar"></i> Ghi nhận thu
                      </button>
                    ` : ''}
                    ${lastReceipt ? `
                      <button type="button" class="button button-outline button-sm btn-print-receipt" data-receipt-id="${lastReceipt.id}" style="color: var(--primary); border-color: var(--primary);">
                        <i class="fa-solid fa-print"></i> Xuất Phiếu Thu
                      </button>
                    ` : ''}
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>
    `;
  }

  // ==================== MODAL TẠO ĐỢT THU ====================
  openCreateCampaignModal(tabContainer) {
    const existing = document.getElementById('fin-campaign-modal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'fin-campaign-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 520px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-bullhorn" style="color: var(--primary);"></i> Tạo Đợt Thu Quỹ Mới</h3>
          <button type="button" class="btn-close-cmp" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-new-campaign" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên đợt thu *</label>
              <input type="text" id="cmp-name" class="form-control" placeholder="VD: Quỹ liên hoan Tất niên 2026" required>
            </div>
            <div class="finance-form-group">
              <label>Định mức / người (VNĐ) *</label>
              <input type="text" id="cmp-amount" class="form-control" placeholder="500.000" required>
            </div>
            <div class="finance-form-group">
              <label>Hạn nộp *</label>
              <input type="date" id="cmp-due" class="form-control" value="${addMonthsIso(todayIso(), 1)}" required>
            </div>
            <div class="finance-form-group full">
              <label>Danh sách thành viên tham gia (mỗi dòng 1 tên) *</label>
              <textarea id="cmp-members" class="form-control" rows="5" style="height: auto; padding: 8px;" placeholder="Nguyễn Văn An&#10;Trần Thị Bình&#10;Lê Hoàng Cường" required>Nguyễn Văn An
Trần Thị Bình
Lê Hoàng Cường
Phạm Minh Đức</textarea>
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-cmp">Hủy</button>
            <button type="submit" class="button button-primary">Tạo đợt thu</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-cmp').forEach((b) => b.addEventListener('click', close));
    this.bindMoneyInput(modal.querySelector('#cmp-amount'));

    modal.querySelector('#form-new-campaign')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = modal.querySelector('#cmp-name')?.value?.trim() || '';
      const amountPerPerson = this.parseFormattedNumber(modal.querySelector('#cmp-amount')?.value);
      const dueDate = modal.querySelector('#cmp-due')?.value || todayIso();
      const rawMembers = modal.querySelector('#cmp-members')?.value || '';
      const members = rawMembers
        .split(/[\n,;]+/)
        .map((s) => s.trim())
        .filter(Boolean);

      if (!name || amountPerPerson <= 0 || members.length === 0) {
        this.showToast('Vui lòng nhập đầy đủ Tên đợt thu, Định mức và Danh sách thành viên.', 'error');
        return;
      }

      const newCmp = {
        id: `CMP-${Date.now()}`,
        name,
        amountPerPerson,
        dueDate,
        members: Array.from(new Set(members)),
      };
      this.fundData.fund_campaigns.unshift(newCmp);
      this.selectedCampaignId = newCmp.id;
      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast('Đã tạo đợt thu quỹ mới!', 'success');
    });
  }

  // ==================== MODAL GHI NHẬN THU QUỸ ====================
  openRecordReceiptModal(campaign, memberName, remaining, tabContainer) {
    const existing = document.getElementById('fin-receipt-input-modal');
    if (existing) existing.remove();

    const modal = document.createElement('div');
    modal.id = 'fin-receipt-input-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 460px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-hand-holding-dollar" style="color: var(--success);"></i> Ghi nhận Thu Quỹ</h3>
          <button type="button" class="btn-close-rec-in" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-record-receipt" style="padding: 16px 18px;">
          <div style="background: var(--bg-card-subtle); padding: 10px 12px; border-radius: 8px; margin-bottom: 12px; font-size: 0.82rem;">
            <div>Đợt thu: <strong>${this.escapeHtml(campaign.name)}</strong></div>
            <div>Người nộp: <strong style="color: var(--primary);">${this.escapeHtml(memberName)}</strong></div>
          </div>
          <div class="finance-form-grid">
            <div class="finance-form-group">
              <label>Số tiền nộp (VNĐ) *</label>
              <input type="text" id="rec-amount" class="form-control" value="${this.formatNumberDots(remaining)}" required style="font-weight: 700;">
            </div>
            <div class="finance-form-group">
              <label>Ngày nộp *</label>
              <input type="date" id="rec-date" class="form-control" value="${todayIso()}" required>
            </div>
            <div class="finance-form-group full">
              <label>Phương thức thanh toán</label>
              <select id="rec-method" class="form-control">
                <option value="CK">Chuyển khoản (CK)</option>
                <option value="Tiền mặt">Tiền mặt</option>
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Ghi chú</label>
              <input type="text" id="rec-note" class="form-control" placeholder="VD: Đã nhận qua VCB...">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-rec-in">Hủy</button>
            <button type="submit" class="button button-primary" style="background: var(--success); border-color: var(--success);">Xác nhận Thu</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-rec-in').forEach((b) => b.addEventListener('click', close));
    this.bindMoneyInput(modal.querySelector('#rec-amount'));

    modal.querySelector('#form-record-receipt')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const amount = this.parseFormattedNumber(modal.querySelector('#rec-amount')?.value);
      const paidDate = modal.querySelector('#rec-date')?.value || todayIso();
      const method = modal.querySelector('#rec-method')?.value || 'CK';
      const note = modal.querySelector('#rec-note')?.value?.trim() || '';

      if (amount <= 0) {
        this.showToast('Số tiền nộp phải lớn hơn 0.', 'error');
        return;
      }

      const nextNum = (this.fundData.fund_receipts || []).length + 1;
      const receiptNo = `PT-${new Date().getFullYear()}-${String(nextNum).padStart(3, '0')}`;
      this.fundData.fund_receipts.push({
        id: `REC-${Date.now()}`,
        receiptNo,
        campaignId: campaign.id,
        memberName,
        amount,
        paidDate,
        method,
        note,
      });
      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã ghi nhận ${receiptNo} cho ${memberName}!`, 'success');
    });
  }

  // ==================== MODAL XEM TRƯỚC & IN / TẢI PNG PHIẾU THU ====================
  openReceiptPreviewModal(receipt, campaign) {
    const existing = document.getElementById('fin-receipt-print-modal');
    if (existing) existing.remove();

    const dateParts = String(receipt.paidDate || todayIso()).split('-');
    const day = dateParts[2] || '01';
    const month = dateParts[1] || '01';
    const year = dateParts[0] || '2026';
    const amountWords = numberToVietnameseWords(receipt.amount);
    const reason = `${campaign?.name || 'Đóng góp quỹ chung'}${receipt.note ? ` (${receipt.note})` : ''}`;

    const modal = document.createElement('div');
    modal.id = 'fin-receipt-print-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 780px; width: 94vw; max-height: 92vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 12px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem; font-weight: 700;"><i class="fa-solid fa-receipt" style="color: var(--primary);"></i> Xem trước Bản in Phiếu Thu (${this.escapeHtml(receipt.receiptNo)})</h3>
          <button type="button" class="btn-close-rec-print" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>

        <div class="modal-body" style="padding: 18px; overflow-y: auto; background: #e2e8f0;">
          <div id="receipt-paper-node" class="receipt-paper">
            <div class="receipt-paper-header">
              <div>
                <div style="font-weight: 700; font-size: 0.96rem;">BAN QUẢN LÝ QUỸ CHUNG / DỰ ÁN</div>
                <div style="font-size: 0.85rem; color: #334155;">Hệ thống Quản trị MAIO</div>
              </div>
              <div style="text-align: right; font-size: 0.88rem;">
                <div><strong>Mẫu số 01 - TT</strong></div>
                <div>Số phiếu: <strong>${this.escapeHtml(receipt.receiptNo)}</strong></div>
              </div>
            </div>

            <div class="receipt-title-block">
              <h2>PHIẾU THU</h2>
              <div style="font-style: italic; font-size: 0.95rem; margin-top: 4px;">
                Ngày ${day} tháng ${month} năm ${year}
              </div>
            </div>

            <div class="receipt-row">Họ và tên người nộp tiền: <strong>${this.escapeHtml(receipt.memberName)}</strong></div>
            <div class="receipt-row">Lý do nộp: ${this.escapeHtml(reason)}</div>
            <div class="receipt-row">Phương thức thanh toán: <strong>${this.escapeHtml(receipt.method || 'Chuyển khoản')}</strong></div>
            <div class="receipt-row">Số tiền: <strong style="font-size: 1.12rem; color: #0f172a;">${this.formatMoney(receipt.amount)}</strong></div>
            <div class="receipt-row">Bằng chữ: <strong style="font-style: italic;">${this.escapeHtml(amountWords)}</strong></div>

            <div class="receipt-sign-grid">
              <div class="receipt-sign-col">
                <strong>Người lập phiếu</strong>
                <span>(Ký, họ tên)</span>
              </div>
              <div class="receipt-sign-col">
                <strong>Người nộp tiền</strong>
                <span>(Ký, họ tên)</span>
                <div style="font-weight: 700; font-size: 0.92rem;">${this.escapeHtml(receipt.memberName)}</div>
              </div>
              <div class="receipt-sign-col">
                <strong>Thủ quỹ</strong>
                <span>(Ký, họ tên)</span>
              </div>
            </div>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 10px; background: var(--bg-card);">
          <button type="button" class="button button-outline btn-close-rec-print">Đóng</button>
          <button type="button" id="btn-download-receipt-png" class="button button-outline" style="color: var(--success); border-color: var(--success);">
            <i class="fa-solid fa-image"></i> Tải ảnh PNG
          </button>
          <button type="button" id="btn-print-receipt-now" class="button button-primary" style="font-weight: 700;">
            <i class="fa-solid fa-print"></i> In Phiếu / Lưu PDF
          </button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-rec-print').forEach((b) => b.addEventListener('click', close));

    modal.querySelector('#btn-print-receipt-now')?.addEventListener('click', () => {
      const paperHtml = modal.querySelector('#receipt-paper-node')?.outerHTML || '';
      const w = window.open('', '_blank', 'width=820,height=650');
      if (!w) {
        this.showToast('Trình duyệt đã chặn cửa sổ in popup. Vui lòng cho phép popup.', 'error');
        return;
      }
      w.document.write(`
        <!DOCTYPE html><html><head><title>Phiếu Thu ${this.escapeHtml(receipt.receiptNo)}</title>
        <style>
          body { font-family: 'Times New Roman', serif; margin: 24px; color: #0f172a; }
          .receipt-paper { border: 1px solid #334155; padding: 28px 34px; max-width: 720px; margin: 0 auto; line-height: 1.6; }
          .receipt-paper-header { display: flex; justify-content: space-between; margin-bottom: 14px; }
          .receipt-title-block { text-align: center; margin: 12px 0 18px; }
          .receipt-title-block h2 { margin: 0; font-size: 24px; }
          .receipt-row { margin-bottom: 8px; font-size: 16px; }
          .receipt-sign-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 16px; margin-top: 32px; text-align: center; }
          .receipt-sign-col strong { display: block; }
          .receipt-sign-col span { display: block; font-size: 13px; font-style: italic; margin-bottom: 58px; }
          @media print { body { margin: 0; } .receipt-paper { border: none; } }
        </style></head><body>${paperHtml}<script>window.onload=function(){window.print();}</script></body></html>
      `);
      w.document.close();
    });

    modal.querySelector('#btn-download-receipt-png')?.addEventListener('click', () => {
      this.downloadReceiptAsPng({ receipt, day, month, year, reason, amountWords });
    });
  }

  downloadReceiptAsPng({ receipt, day, month, year, reason, amountWords }) {
    const canvas = document.createElement('canvas');
    const W = 1200;
    const H = 760;
    canvas.width = W;
    canvas.height = H;
    const ctx = canvas.getContext('2d');
    if (!ctx) return;

    ctx.fillStyle = '#ffffff';
    ctx.fillRect(0, 0, W, H);
    ctx.strokeStyle = '#334155';
    ctx.lineWidth = 3;
    ctx.strokeRect(28, 28, W - 56, H - 56);

    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 22px "Times New Roman", serif';
    ctx.fillText('BAN QUẢN LÝ QUỸ CHUNG / DỰ ÁN', 64, 78);
    ctx.font = '19px "Times New Roman", serif';
    ctx.fillStyle = '#334155';
    ctx.fillText('Hệ thống Quản trị MAIO', 64, 108);

    ctx.textAlign = 'right';
    ctx.fillStyle = '#0f172a';
    ctx.font = 'bold 20px "Times New Roman", serif';
    ctx.fillText('Mẫu số 01 - TT', W - 64, 78);
    ctx.font = '20px "Times New Roman", serif';
    ctx.fillText(`Số phiếu: ${receipt.receiptNo}`, W - 64, 108);

    ctx.textAlign = 'center';
    ctx.font = 'bold 38px "Times New Roman", serif';
    ctx.fillText('PHIẾU THU', W / 2, 180);
    ctx.font = 'italic 22px "Times New Roman", serif';
    ctx.fillText(`Ngày ${day} tháng ${month} năm ${year}`, W / 2, 218);

    ctx.textAlign = 'left';
    ctx.font = '23px "Times New Roman", serif';
    ctx.fillText(`Họ và tên người nộp tiền:  ${receipt.memberName}`, 64, 286);
    ctx.fillText(`Lý do nộp:  ${reason.slice(0, 72)}`, 64, 330);
    ctx.fillText(`Phương thức thanh toán:  ${receipt.method || 'Chuyển khoản'}`, 64, 374);
    ctx.font = 'bold 26px "Times New Roman", serif';
    ctx.fillText(`Số tiền:  ${this.formatMoney(receipt.amount)}`, 64, 422);
    ctx.font = 'italic bold 22px "Times New Roman", serif';
    ctx.fillText(`Bằng chữ:  ${amountWords}`, 64, 466);

    const cols = [240, 600, 960];
    const titles = ['Người lập phiếu', 'Người nộp tiền', 'Thủ quỹ'];
    ctx.textAlign = 'center';
    cols.forEach((x, idx) => {
      ctx.font = 'bold 22px "Times New Roman", serif';
      ctx.fillText(titles[idx], x, 548);
      ctx.font = 'italic 18px "Times New Roman", serif';
      ctx.fillText('(Ký, họ tên)', x, 576);
      if (idx === 1) {
        ctx.font = 'bold 21px "Times New Roman", serif';
        ctx.fillText(receipt.memberName, x, 678);
      }
    });

    const a = document.createElement('a');
    a.href = canvas.toDataURL('image/png');
    a.download = `PhieuThu_${receipt.receiptNo}.png`;
    a.click();
    this.showToast(`Đã tải ảnh PhieuThu_${receipt.receiptNo}.png!`, 'success');
  }
}

export const financeManager = new FinanceManager();
