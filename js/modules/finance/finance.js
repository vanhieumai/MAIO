/**
 * MAIO Finance Module
 * Quản lý Chi tiêu Cá nhân (01_CaNhan) & Quỹ chung Công ty / Dự án (02_QuyChung)
 * Lưu trữ Local-first + Đồng bộ JSON tách biệt lên Google Drive:
 *   - MAIO_Data/03_QuanLy_ChiTieu/01_CaNhan/personal_finance.json  { transactions, investments }
 *   - MAIO_Data/03_QuanLy_ChiTieu/02_QuyChung/company_fund.json      { openingBalance, fund_campaigns, fund_receipts, fund_expenses }
 */

import { gdrive } from '../../core/gdrive.js?v=6.7';
import { normalizeUtilitiesData, renderUtilitiesArea, openExportAllocationSummaryModal } from './utilities.js?v=1.3';

const PERSONAL_CATEGORIES = {
  expense: ['Ăn uống', 'Di chuyển', 'Hóa đơn & Tiện ích', 'Mua sắm', 'Nhà ở', 'Sức khỏe', 'Giải trí', 'Hiếu hỉ / Quà tặng', 'Khác'],
  income: ['Lương', 'Thưởng dự án', 'Phụ cấp', 'Lãi đầu tư / Tiết kiệm', 'Thu nhập khác'],
  transfer: ['Chuyển khoản nội bộ', 'Nạp ví điện tử', 'Rút tiền mặt'],
};

const WALLETS = ['Tiền mặt', 'Ngân hàng', 'Ví điện tử'];

const FUND_ACCOUNT_TYPES = ['Quỹ nội bộ', 'Tiền mặt', 'TK Thanh toán', 'Tiền gửi tiết kiệm'];

const FUND_INCOME_CATEGORIES = [
  'Thu quỹ định kỳ / Đóng góp',
  'Tiền PCCC + CPC',
  'Tiền PCCC',
  'Tiền Phun thuốc muỗi',
  'Thu phí Mặt bằng & Gửi xe',
  'Hoàn ứng / Thu khác',
];

const FUND_EXPENSE_CATEGORIES = [
  'Chi phí PCCC & An toàn',
  'Chi phí Phun thuốc muỗi & Vệ sinh',
  'Tiếp khách, Chè nước & Họp giao ban',
  'Mua sắm Vật tư, Trang thiết bị',
  'Văn phòng phẩm & In ấn',
  'Chi phí chung / Điều phối BCH',
  'Hoàn trả / Tạm ứng',
  'Chi khác',
];

const FUND_TRANSFER_CATEGORIES = ['Chuyển tiền nội bộ giữa các TK'];

const FUND_VOUCHER_STATUSES = [
  'Đã ký xác nhận',
  'Đủ số liệu - Chưa ký',
  'Đã ký - Cần sửa phiếu',
  'Thiếu số liệu & chưa ký',
];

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
      dataVersion: 2,
      openingBalance: 0,
      fund_accounts: [],
      fund_budgets: {},
      fund_ledger: [],
      fund_campaigns: [],
      fund_receipts: [],
      fund_expenses: [],
      fund_settings: {},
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

    // Trạng thái Tab 02: Khu vực con, đợt thu & bộ lọc nhật ký
    this.activeMainTab = 'fund'; // Mặc định ưu tiên mở Quỹ chung Công ty / Dự án trước
    this.personalAmountsVisible = false; // Mặc định ẩn số tiền tổng hợp cá nhân
    this.activeFundArea = 'overview'; // 'overview' | 'campaigns' | 'ledger'
    this.selectedCampaignId = '';
    this.fundLedgerFormType = 'Chi'; // 'Thu' | 'Chi' | 'Chuyển quỹ'
    this.fundLedgerFilter = { type: 'all', accountId: 'all', category: 'all', fromDate: '', toDate: '', search: '' };
    this.selectedLedgerTxId = '';
    this._driveBlobCache = new Map();
    this.fundExpenseSearch = '';
  }

  getStorageKeys() {
    const email = (gdrive?.currentUser?.email || 'local').toLowerCase().replace(/[^a-z0-9]/g, '_');
    return {
      personal: `maio_finance_personal_${email}`,
      fund: `maio_finance_fund_${email}`,
      pendingSync: `maio_finance_pending_sync_${email}`,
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

  migrateLegacyLocalToUser(email) {
    if (!email || email === 'local' || email === 'local_user@maio.local') return;
    const keys = this.getStorageKeys();
    const legacyCandidates = ['local', 'local_user_maio_local'];

    if (!localStorage.getItem(keys.fund)) {
      for (const leg of legacyCandidates) {
        const raw = localStorage.getItem(`maio_finance_fund_${leg}`);
        if (raw) {
          localStorage.setItem(keys.fund, raw);
          break;
        }
      }
    }
    if (!localStorage.getItem(keys.personal)) {
      for (const leg of legacyCandidates) {
        const raw = localStorage.getItem(`maio_finance_personal_${leg}`);
        if (raw) {
          localStorage.setItem(keys.personal, raw);
          break;
        }
      }
    }
  }

  async syncOnSignIn(user) {
    if (!user || user.isOffline || !gdrive.isSignedIn()) return;
    this.migrateLegacyLocalToUser(user.email);
    this.loadFromLocal();
    this.isInitialized = true;
    await this.loadFromDrive({ silent: true, pushIfMissing: true });
    this.render();
  }

  scheduleAutoDriveSync() {
    if (!gdrive || !gdrive.currentUser || gdrive.currentUser?.isOffline) return;
    if (this._autoSyncTimer) clearTimeout(this._autoSyncTimer);
    this._autoSyncTimer = setTimeout(() => {
      this._autoSyncTimer = null;
      this.syncToDrive({ silent: true }).catch((err) => {
        console.warn('Auto Drive sync (Finance) warning:', err);
      });
    }, 1500);
  }

  createMockPersonalData() {
    return {
      transactions: [],
      investments: [],
    };
  }

  createMockFundData() {
    return {
      dataVersion: 2,
      openingBalance: 0,
      fund_accounts: [],
      fund_budgets: {},
      fund_ledger: [],
      fund_campaigns: [],
      fund_receipts: [],
      fund_expenses: [],
      fund_utilities: normalizeUtilitiesData(null),
    };
  }

  normalizeFundDataShape(parsed) {
    const def = this.createMockFundData();
    // Nếu localStorage đang lưu bộ mock v1 cũ (openingBalance 15tr + CMP-01/CMP-02) -> tự nâng cấp lên dữ liệu chuẩn 2 file Excel
    const isLegacyV1Mock =
      (!parsed?.dataVersion || Number(parsed.dataVersion) < 2) &&
      !Array.isArray(parsed?.fund_ledger) &&
      Number(parsed?.openingBalance) === 15000000;
    if (isLegacyV1Mock) {
      try {
        const keys = this.getStorageKeys();
        localStorage.setItem(keys.fund, JSON.stringify(def));
      } catch (_) {}
      return def;
    }

    const accounts = Array.isArray(parsed?.fund_accounts) && parsed.fund_accounts.length > 0
      ? parsed.fund_accounts
      : def.fund_accounts;
    let ledger = Array.isArray(parsed?.fund_ledger) ? parsed.fund_ledger : null;
    if (!ledger) {
      // Tự chuyển đổi từ dữ liệu cũ (fund_expenses) sang fund_ledger nếu localStorage cũ chưa có
      ledger = [];
      (Array.isArray(parsed?.fund_expenses) ? parsed.fund_expenses : []).forEach((ex) => {
        ledger.push({
          id: ex.id || `FL-${Date.now()}-${Math.random()}`,
          voucherNo: ex.voucherNo || 'PC',
          date: ex.date || todayIso(),
          type: 'Chi',
          accountId: accounts[0]?.id || 'TK-QUY-01',
          toAccountId: '',
          category: ex.category || 'Chi khác / Tạm ứng',
          amount: Number(ex.amount) || 0,
          content: ex.content || '',
          party: ex.receiver || '',
          note: ex.note || '',
        });
      });
      if (ledger.length === 0 && (!parsed?.fund_campaigns || parsed.fund_campaigns.length <= 2)) {
        ledger = def.fund_ledger;
      }
    }
    const campaigns = Array.isArray(parsed?.fund_campaigns) ? parsed.fund_campaigns : def.fund_campaigns;
    let receipts = Array.isArray(parsed?.fund_receipts) ? parsed.fund_receipts : [];
    let migratedMosquito = false;

    const mosquitoUnits = [
      { unitName: 'CTC', expectedAmount: 1300000 },
      { unitName: 'TID', expectedAmount: 500000 },
      { unitName: 'NSH', expectedAmount: 500000 },
      { unitName: 'KD', expectedAmount: 1300000 },
      { unitName: 'Pado', expectedAmount: 500000 },
      { unitName: 'Hisung', expectedAmount: 500000 },
      { unitName: 'Audoor', expectedAmount: 500000 },
      { unitName: 'Trường Phát', expectedAmount: 500000 },
      { unitName: 'SHVN', expectedAmount: 500000 },
    ];

    campaigns.forEach((cmp) => {
      const nameNorm = this.removeAccents(cmp?.name || '');
      if (!nameNorm.includes('phun thuoc muoi')) return;
      const curItems = this.getCampaignItemsNormalized(cmp);
      const isSingleTemp =
        curItems.length === 1 &&
        this.removeAccents(curItems[0]?.unitName || '').includes('cac don vi');
      if (!isSingleTemp) return;

      const templateFrom = curItems[0]?.fromDate || '';
      const templateTo = curItems[0]?.toDate || cmp.dueDate || '';
      cmp.items = mosquitoUnits.map((u) => ({
        unitName: u.unitName,
        monthlyFee: u.expectedAmount,
        months: 1,
        expectedAmount: u.expectedAmount,
        fromDate: templateFrom,
        toDate: templateTo,
        signer: '',
        voucherStatus: 'Đủ số liệu - Chưa ký',
        note: '',
      }));
      cmp.members = mosquitoUnits.map((u) => u.unitName);

      const cmpRecs = receipts.filter((r) => r.campaignId === cmp.id);
      const tempRec = cmpRecs.find((r) => this.removeAccents(r.memberName || '').includes('cac don vi'));
      if (tempRec) {
        const otherRecs = receipts.filter((r) => !(r.campaignId === cmp.id && this.removeAccents(r.memberName || '').includes('cac don vi')));
        const baseYear = String(tempRec.paidDate || todayIso()).slice(0, 4) || String(new Date().getFullYear());
        const splitRecs = mosquitoUnits.map((u, idx) => ({
          id: `${tempRec.id}-U${idx + 1}`,
          receiptNo: idx === 0 ? (tempRec.receiptNo || `PT-${baseYear}-001`) : `${tempRec.receiptNo || `PT-${baseYear}`}-${idx + 1}`,
          campaignId: cmp.id,
          memberName: u.unitName,
          amount: u.expectedAmount,
          paidDate: tempRec.paidDate || cmp.dueDate || todayIso(),
          method: tempRec.method || 'CK',
          ledgerId: tempRec.ledgerId || '',
          note: '',
        }));
        receipts = [...otherRecs, ...splitRecs];
      }
      migratedMosquito = true;
    });

    // Tách dòng thu gộp "Nhận từ 9 nhà thầu" (6.100.000 đ) trong Sổ Nhật ký thành 9 giao dịch riêng lẻ
    const expandedLedger = [];
    ledger.forEach((tx) => {
      const cNorm = this.removeAccents(tx?.content || '');
      const catNorm = this.removeAccents(tx?.category || '');
      const isGroupedMosquitoTx =
        tx?.type === 'Thu' &&
        Number(tx?.amount) === 6100000 &&
        (cNorm.includes('nhan tu 9 nha thau') || catNorm.includes('phun thuoc muoi'));

      if (!isGroupedMosquitoTx) {
        expandedLedger.push(tx);
        return;
      }

      const baseId = tx.id || 'FL-01';
      const baseVoucher = tx.voucherNo || 'PT-001';
      mosquitoUnits.forEach((u, idx) => {
        const splitId = `${baseId}-U${idx + 1}`;
        expandedLedger.push({
          id: splitId,
          voucherNo: `${baseVoucher}-${idx + 1}`,
          date: tx.date || '2026-11-01',
          type: 'Thu',
          accountId: tx.accountId || accounts[0]?.id || 'TK-QUY-01',
          toAccountId: '',
          category: tx.category || 'Tiền Phun thuốc muỗi',
          amount: u.expectedAmount,
          content: u.unitName,
          party: tx.party || 'Quỹ',
          note: tx.note || '',
        });
        receipts.forEach((r) => {
          if ((r.ledgerId === baseId || !r.ledgerId) && r.memberName === u.unitName && Number(r.amount) === u.expectedAmount) {
            r.ledgerId = splitId;
          }
        });
      });
      migratedMosquito = true;
    });
    ledger = expandedLedger;

    if (migratedMosquito) {
      this._pendingMigratedSync = true;
    }

    return {
      dataVersion: 2,
      openingBalance: Number(parsed?.openingBalance) || 0,
      fund_accounts: accounts,
      fund_budgets: parsed?.fund_budgets && typeof parsed.fund_budgets === 'object' ? parsed.fund_budgets : def.fund_budgets,
      fund_ledger: ledger,
      fund_campaigns: campaigns,
      fund_receipts: receipts,
      fund_expenses: Array.isArray(parsed?.fund_expenses) ? parsed.fund_expenses : [],
      fund_utilities: normalizeUtilitiesData(parsed?.fund_utilities),
      fund_settings: parsed?.fund_settings && typeof parsed.fund_settings === 'object' ? parsed.fund_settings : {},
    };
  }

  getFundSettings() {
    const s = this.fundData?.fund_settings && typeof this.fundData.fund_settings === 'object' ? this.fundData.fund_settings : {};
    return {
      organizationName: s.organizationName || 'BAN QUẢN LÝ QUỸ CHUNG / DỰ ÁN',
      subOrgName: s.subOrgName || 'Hệ thống Quản trị MAIO',
      projectName: s.projectName || 'Westlake Residential',
      receiptIssuer: s.receiptIssuer || '',
      treasurerName: s.treasurerName || '',
      defaultDescription: s.defaultDescription || 'Đơn vị quản lý: VNCN E&C',
    };
  }

  computeCampaignStats(cmp) {
    const items = this.getCampaignItemsNormalized(cmp);
    const totalExpected = items.reduce((s, it) => s + (Number(it.expectedAmount) || 0), 0);
    const cmpReceipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === cmp.id);
    const totalPaid = cmpReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
    const paidCount = items.filter((it) => {
      if (it.expectedAmount <= 0) return false;
      const paid = cmpReceipts.filter((r) => r.memberName === it.unitName).reduce((s, r) => s + (Number(r.amount) || 0), 0);
      return paid >= it.expectedAmount;
    }).length;
    const remaining = Math.max(0, totalExpected - totalPaid);
    const pct = totalExpected > 0 ? Math.min(100, Math.round((totalPaid / totalExpected) * 100)) : 0;
    const cmpExpenses = (this.fundData.fund_ledger || []).filter((tx) => tx.type === 'Chi' && tx.campaignId === cmp.id);
    const totalSpent = cmpExpenses.reduce((s, tx) => s + (Number(tx.amount) || 0), 0);
    const netRemaining = totalPaid - totalSpent;
    return {
      totalMembers: items.length,
      paidCount,
      totalExpected,
      totalPaid,
      remaining,
      pct,
      spentCount: cmpExpenses.length,
      totalSpent,
      netRemaining,
    };
  }

  getSortedCampaignEntries(campaigns = this.fundData.fund_campaigns || []) {
    return campaigns
      .map((cmp, index) => {
        const stats = this.computeCampaignStats(cmp);
        const isDone = stats.totalMembers > 0 && stats.remaining <= 0 && stats.paidCount >= stats.totalMembers;
        return { cmp, stats, isDone, index };
      })
      .sort((a, b) => {
        if (a.isDone !== b.isDone) return a.isDone ? 1 : -1;
        const da = String(a.cmp.dueDate || '');
        const db = String(b.cmp.dueDate || '');
        if (da !== db) return db.localeCompare(da);
        return a.index - b.index;
      });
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
        this.fundData = this.normalizeFundDataShape(JSON.parse(rawF));
      } else {
        this.fundData = this.createMockFundData();
        this.saveFundLocal();
      }
    } catch (e) {
      this.fundData = this.createMockFundData();
    }
  }

  savePersonalLocal(skipAutoSync = false) {
    const keys = this.getStorageKeys();
    if (!skipAutoSync && this.personalData) {
      this.personalData.updatedAt = new Date().toISOString();
    }
    try {
      localStorage.setItem(keys.personal, JSON.stringify(this.personalData));
      if (!skipAutoSync) localStorage.setItem(keys.pendingSync, '1');
    } catch (e) {}
    if (!skipAutoSync) this.scheduleAutoDriveSync();
  }

  saveFundLocal(skipAutoSync = false) {
    const keys = this.getStorageKeys();
    if (!skipAutoSync && this.fundData) {
      this.fundData.updatedAt = new Date().toISOString();
    }
    try {
      localStorage.setItem(keys.fund, JSON.stringify(this.fundData));
      if (!skipAutoSync) localStorage.setItem(keys.pendingSync, '1');
    } catch (e) {}
    if (!skipAutoSync) this.scheduleAutoDriveSync();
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
    const raw = String(isoStr).trim();
    if (/^\d{1,2}\/\d{1,2}\/\d{4}$/.test(raw)) {
      const [d, m, y] = raw.split('/');
      return `${d.padStart(2, '0')}/${m.padStart(2, '0')}/${y}`;
    }
    const parts = raw.split('-');
    if (parts.length !== 3) return raw;
    if (parts[0].length === 4) return `${parts[2].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[0]}`;
    return `${parts[0].padStart(2, '0')}/${parts[1].padStart(2, '0')}/${parts[2]}`;
  }

  parseFlexibleDateToIso(val) {
    if (val === null || val === undefined || val === '') return '';
    if (val instanceof Date && !isNaN(val.getTime())) {
      const y = val.getFullYear();
      const m = String(val.getMonth() + 1).padStart(2, '0');
      const d = String(val.getDate()).padStart(2, '0');
      return y >= 1900 && y <= 2100 ? `${y}-${m}-${d}` : '';
    }
    if (typeof val === 'number' && Number.isFinite(val) && val > 20000 && val < 100000) {
      const dt = new Date(Math.round((val - 25569) * 86400 * 1000));
      if (!isNaN(dt.getTime())) {
        const y = dt.getUTCFullYear();
        const m = String(dt.getUTCMonth() + 1).padStart(2, '0');
        const d = String(dt.getUTCDate()).padStart(2, '0');
        return y >= 1900 && y <= 2100 ? `${y}-${m}-${d}` : '';
      }
    }
    const s = String(val).trim();
    if (/^\d{4}[-/]\d{1,2}[-/]\d{1,2}/.test(s)) {
      const m = s.match(/^(\d{4})[-/](\d{1,2})[-/](\d{1,2})/);
      if (m) {
        const y = Number(m[1]);
        if (y >= 1900 && y <= 2100) return `${m[1]}-${m[2].padStart(2, '0')}-${m[3].padStart(2, '0')}`;
      }
    }
    if (/^\d{1,2}[-/]\d{1,2}[-/]\d{4}$/.test(s)) {
      const m = s.match(/^(\d{1,2})[-/](\d{1,2})[-/](\d{4})$/);
      if (m) {
        const d = m[1].padStart(2, '0');
        const mo = m[2].padStart(2, '0');
        const y = Number(m[3]);
        if (y >= 1900 && y <= 2100) return `${m[3]}-${mo}-${d}`;
      }
    }
    return '';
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
    const fmt = () => {
      const digits = String(inputEl.value || '').replace(/[^\d]/g, '');
      if (!digits) {
        inputEl.value = '';
        return;
      }
      const clean = digits.replace(/^0+(?=\d)/, '');
      inputEl.value = clean.replace(/\B(?=(\d{3})+(?!\d))/g, '.');
    };
    inputEl.addEventListener('input', fmt);
    if (inputEl.value) fmt();
  }

  bindTransferAccountSwap(srcSel, dstSel) {
    if (!srcSel || !dstSel) return;
    let prevSrc = srcSel.value;
    let prevDst = dstSel.value;
    const pickOther = (sel, avoidVal) => {
      const opt = Array.from(sel.options).find((o) => o.value !== avoidVal);
      return opt ? opt.value : avoidVal;
    };
    if (srcSel.value === dstSel.value && dstSel.options.length > 1) {
      dstSel.value = pickOther(dstSel, srcSel.value);
      prevDst = dstSel.value;
    }
    srcSel.addEventListener('change', () => {
      if (srcSel.value === dstSel.value && dstSel.options.length > 1) {
        dstSel.value = prevSrc && prevSrc !== srcSel.value ? prevSrc : pickOther(dstSel, srcSel.value);
      }
      prevSrc = srcSel.value;
      prevDst = dstSel.value;
    });
    dstSel.addEventListener('change', () => {
      if (dstSel.value === srcSel.value && srcSel.options.length > 1) {
        srcSel.value = prevDst && prevDst !== dstSel.value ? prevDst : pickOther(srcSel, dstSel.value);
      }
      prevSrc = srcSel.value;
      prevDst = dstSel.value;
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
  async syncToDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    if (!gdrive || gdrive.currentUser?.isOffline) {
      if (!silent) this.showToast('Hãy đăng nhập Google Drive để đồng bộ đám mây.', 'info');
      return;
    }
    if (!gdrive.isSignedIn()) {
      const refreshed = await gdrive.trySilentRefreshToken();
      if (!refreshed || !gdrive.isSignedIn()) {
        if (!silent) this.showToast('Phiên Google Drive đã hết hạn — hãy đăng nhập lại để đồng bộ.', 'info');
        return;
      }
    }
    try {
      if (!silent) this.showToast('Đang đồng bộ 01_CaNhan & 02_QuyChung lên Google Drive...', 'info');
      const folderPersonal = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '01_CaNhan']);
      const folderFund = await gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '02_QuyChung']);
      const nowIso = new Date().toISOString();
      if (this.personalData) this.personalData.updatedAt = nowIso;
      if (this.fundData) this.fundData.updatedAt = nowIso;

      await gdrive.saveJsonFile(
        'personal_finance.json',
        {
          schema: 'maio_personal_finance_v1',
          updatedAt: nowIso,
          ...this.personalData,
        },
        folderPersonal
      );

      await gdrive.saveJsonFile(
        'company_fund.json',
        {
          schema: 'maio_company_fund_v1',
          updatedAt: nowIso,
          ...this.fundData,
        },
        folderFund
      );

      const keys = this.getStorageKeys();
      try {
        localStorage.setItem(keys.personal, JSON.stringify(this.personalData));
        localStorage.setItem(keys.fund, JSON.stringify(this.fundData));
        localStorage.removeItem(keys.pendingSync);
      } catch (_) {}

      if (!silent) this.showToast('Đã đồng bộ thành công lên MAIO_Data/03_QuanLy_ChiTieu!', 'success');
    } catch (err) {
      console.error('Finance Drive sync error:', err);
      if (!silent) this.showToast(`Lỗi đồng bộ Drive: ${err.message || err}`, 'error');
    }
  }

  async loadFromDrive(opts = {}) {
    const silent = Boolean(opts.silent);
    const pushIfMissing = Boolean(opts.pushIfMissing);
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) {
      if (!silent) this.showToast('Hãy đăng nhập Google Drive để tải dữ liệu từ đám mây.', 'info');
      return;
    }
    try {
      if (!silent) this.showToast('Đang tải dữ liệu từ MAIO_Data/03_QuanLy_ChiTieu...', 'info');
      const [folderPersonal, folderFund] = await Promise.all([
        gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '01_CaNhan']),
        gdrive.ensureFolderPath(['03_QuanLy_ChiTieu', '02_QuyChung']),
      ]);

      let needPushLocalToDrive = false;
      const keys = this.getStorageKeys();
      const hasPendingLocal = localStorage.getItem(keys.pendingSync) === '1';

      const [pFiles, fFiles] = await Promise.all([
        gdrive.listProjectFiles(folderPersonal),
        gdrive.listProjectFiles(folderFund),
      ]);

      const pFile = (pFiles || []).find((f) => f.name === 'personal_finance.json');
      const fFile = (fFiles || []).find((f) => f.name === 'company_fund.json');
      const [pJson, fJson] = await Promise.all([
        pFile ? gdrive.readJsonFile(pFile.id) : Promise.resolve(null),
        fFile ? gdrive.readJsonFile(fFile.id) : Promise.resolve(null),
      ]);

      const localPersonalMs = Date.parse(this.personalData?.updatedAt || '') || 0;
      const remotePersonalMs = Date.parse(pJson?.updatedAt || pFile?.modifiedTime || '') || 0;

      if (pJson) {
        if (!pushIfMissing && hasPendingLocal && localPersonalMs > remotePersonalMs + 2000 && (this.personalData?.transactions?.length || this.personalData?.investments?.length)) {
          needPushLocalToDrive = true;
        } else {
          this.personalData = {
            updatedAt: pJson.updatedAt || pFile?.modifiedTime || new Date().toISOString(),
            transactions: Array.isArray(pJson.transactions) ? pJson.transactions : [],
            investments: Array.isArray(pJson.investments) ? pJson.investments : [],
          };
          this.savePersonalLocal(true);
        }
      } else if (!pFile) {
        needPushLocalToDrive = true;
      }

      const localFundMs = Date.parse(this.fundData?.updatedAt || '') || 0;
      const remoteFundMs = Date.parse(fJson?.updatedAt || fFile?.modifiedTime || '') || 0;

      if (fJson) {
        if (!pushIfMissing && hasPendingLocal && localFundMs > remoteFundMs + 2000 && (this.fundData?.fund_campaigns?.length || this.fundData?.fund_ledger?.length)) {
          needPushLocalToDrive = true;
        } else {
          this.fundData = this.normalizeFundDataShape(fJson);
          this.fundData.updatedAt = fJson.updatedAt || fFile?.modifiedTime || new Date().toISOString();
          this.saveFundLocal(true);
        }
      } else if (!fFile) {
        needPushLocalToDrive = true;
      }

      if ((needPushLocalToDrive && (pushIfMissing || hasPendingLocal || localPersonalMs > remotePersonalMs + 2000 || localFundMs > remoteFundMs + 2000)) || this._pendingMigratedSync) {
        this._pendingMigratedSync = false;
        await this.syncToDrive({ silent: true });
      }

      this.render();
      if (!silent) this.showToast('Đã tải dữ liệu Chi tiêu từ Google Drive!', 'success');
    } catch (err) {
      console.error('Finance Drive load error:', err);
      if (!silent) this.showToast(`Lỗi tải từ Drive: ${err.message || err}`, 'error');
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

  removeAccents(str) {
    return String(str || '')
      .normalize('NFD')
      .replace(/[\u0300-\u036f]/g, '')
      .replace(/đ/g, 'd')
      .replace(/Đ/g, 'D')
      .toLowerCase();
  }

  computeFundAccountBalances() {
    const accounts = (this.fundData.fund_accounts || []).map((acc) => ({
      ...acc,
      inflow: 0,
      outflow: 0,
      currentBalance: Number(acc.openingBalance) || 0,
    }));
    const byId = new Map(accounts.map((a) => [a.id, a]));
    const fallbackAcc = accounts[0] || null;

    (this.fundData.fund_ledger || []).forEach((tx) => {
      const amt = Number(tx.amount) || 0;
      const src = byId.get(tx.accountId) || fallbackAcc;
      if (tx.type === 'Thu') {
        if (src) {
          src.inflow += amt;
          src.currentBalance += amt;
        }
      } else if (tx.type === 'Chi') {
        if (src) {
          src.outflow += amt;
          src.currentBalance -= amt;
        }
      } else if (tx.type === 'Chuyển quỹ') {
        if (src) {
          src.outflow += amt;
          src.currentBalance -= amt;
        }
        const dst = byId.get(tx.toAccountId);
        if (dst) {
          dst.inflow += amt;
          dst.currentBalance += amt;
        }
      }
    });

    return accounts;
  }

  computeFundLedgerStats() {
    const accounts = this.computeFundAccountBalances();
    const opening = accounts.reduce((s, a) => s + (Number(a.openingBalance) || 0), 0);
    let totalReceipts = 0;
    let totalExpenses = 0;

    (this.fundData.fund_ledger || []).forEach((tx) => {
      const amt = Number(tx.amount) || 0;
      if (tx.type === 'Thu') totalReceipts += amt;
      else if (tx.type === 'Chi') totalExpenses += amt;
    });

    const currentBalance = accounts.reduce((s, a) => s + a.currentBalance, 0);
    return { opening, totalReceipts, totalExpenses, currentBalance, accounts };
  }

  // ==================== RENDER CHÍNH ====================
  render() {
    const root = document.getElementById('finance-module-root');
    if (!root) return;

    const isPersonal = this.activeMainTab === 'personal';

    document.querySelectorAll('#finance-subnav-bar [data-fin-tab]').forEach((btn) => {
      btn.classList.toggle('active', btn.getAttribute('data-fin-tab') === (isPersonal ? 'personal' : 'fund'));
    });
    const syncLabelEl = document.getElementById('finance-drive-sync-label');
    if (syncLabelEl) {
      syncLabelEl.textContent = `${isPersonal ? 'Cá nhân' : 'Quỹ chung'} • Tự động`;
    }

    if (!this._subnavBound) {
      this._subnavBound = true;
      document.querySelectorAll('#finance-subnav-bar [data-fin-tab]').forEach((btn) => {
        btn.addEventListener('click', () => {
          const nextTab = btn.getAttribute('data-fin-tab') || 'fund';
          if (nextTab === 'personal' && this.activeMainTab !== 'personal') {
            this.personalAmountsVisible = false;
          }
          this.activeMainTab = nextTab;
          this.render();
        });
      });
    }

    root.innerHTML = `<div id="finance-tab-body"></div>`;

    const bodyEl = root.querySelector('#finance-tab-body');
    if (isPersonal) {
      this.renderPersonalTab(bodyEl);
    } else {
      this.renderFundTab(bodyEl);
    }
  }

  // ==================== TAB 02: CHI TIÊU CÁ NHÂN ====================
  formatPersonalSummaryMoney(val, prefix = '') {
    if (!this.personalAmountsVisible) return '•••••••• đ';
    return `${prefix}${this.formatMoney(val)}`;
  }

  renderPersonalTab(container) {
    const isDaily = this.activePersonalArea === 'daily';
    const isVis = Boolean(this.personalAmountsVisible);
    container.innerHTML = `
      <div style="display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-bottom: 14px; flex-wrap: wrap;">
        <div style="display: flex; gap: 8px; flex-wrap: wrap;">
          <button type="button" class="button ${isDaily ? 'button-primary' : 'button-outline'} button-sm" data-p-area="daily">
            <i class="fa-solid fa-receipt"></i> Khu vực A: Thu Chi Hàng Ngày
          </button>
          <button type="button" class="button ${!isDaily ? 'button-primary' : 'button-outline'} button-sm" data-p-area="assets">
            <i class="fa-solid fa-chart-line"></i> Khu vực B: Tiền Gửi & Đầu Tư (Tài sản)
          </button>
        </div>
        <button type="button" id="btn-toggle-personal-amounts" class="button button-outline button-sm" style="color: ${isVis ? '#d97706' : '#475569'}; border-color: ${isVis ? '#fcd34d' : '#cbd5e1'};" title="Ẩn / Hiện số tiền tổng hợp cá nhân">
          <i class="fa-solid ${isVis ? 'fa-eye-slash' : 'fa-eye'}"></i> ${isVis ? 'Ẩn số tiền' : 'Hiện số tiền'}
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

    container.querySelector('#btn-toggle-personal-amounts')?.addEventListener('click', () => {
      this.personalAmountsVisible = !this.personalAmountsVisible;
      this.renderPersonalTab(container);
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
          <div class="finance-kpi-value" style="color: var(--success);">${this.formatPersonalSummaryMoney(stats.monthIncome, '+')}</div>
          <div class="finance-kpi-sub">Tháng ${todayIso().slice(5, 7)}/${todayIso().slice(0, 4)}</div>
        </div>
        <div class="finance-kpi-card kpi-red">
          <div class="finance-kpi-label"><span>Tổng Chi tháng này</span><i class="fa-solid fa-arrow-trend-down" style="color: var(--danger);"></i></div>
          <div class="finance-kpi-value" style="color: var(--danger);">${this.formatPersonalSummaryMoney(stats.monthExpense, '-')}</div>
          <div class="finance-kpi-sub">Chênh lệch Thu - Chi: <strong>${this.formatPersonalSummaryMoney(stats.monthIncome - stats.monthExpense)}</strong></div>
        </div>
        <div class="finance-kpi-card" style="grid-column: span 2;">
          <div class="finance-kpi-label"><span>Số dư hiện tại (Theo nguồn tiền)</span><i class="fa-solid fa-wallet" style="color: var(--primary);"></i></div>
          <div class="finance-kpi-value" style="color: var(--primary);">${this.formatPersonalSummaryMoney(stats.totalBalance)}</div>
          <div class="finance-wallet-pills">
            ${WALLETS.map((w) => `<span class="finance-wallet-pill">${w}: <strong>${this.formatPersonalSummaryMoney(stats.balances[w] || 0)}</strong></span>`).join('')}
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

          <div style="display: flex; flex-wrap: wrap; gap: 6px; align-items: center; margin-bottom: 10px;">
            <select id="tx-filter-month" class="form-control" style="width: 128px; flex: 0 0 128px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.txFilter.month === 'all' ? 'selected' : ''}>Tất cả các tháng</option>
              ${monthOpts.map((m) => `<option value="${m}" ${this.txFilter.month === m ? 'selected' : ''}>Tháng ${m.slice(5)}/${m.slice(0, 4)}</option>`).join('')}
            </select>
            <select id="tx-filter-type" class="form-control" style="width: 112px; flex: 0 0 112px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.txFilter.type === 'all' ? 'selected' : ''}>Tất cả loại</option>
              <option value="income" ${this.txFilter.type === 'income' ? 'selected' : ''}>Thu nhập</option>
              <option value="expense" ${this.txFilter.type === 'expense' ? 'selected' : ''}>Chi tiêu</option>
              <option value="transfer" ${this.txFilter.type === 'transfer' ? 'selected' : ''}>Chuyển ví</option>
            </select>
            <select id="tx-filter-cat" class="form-control" style="width: 145px; flex: 0 1 145px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.txFilter.category === 'all' ? 'selected' : ''}>Tất cả danh mục</option>
              ${allCats.map((c) => `<option value="${this.escapeHtml(c)}" ${this.txFilter.category === c ? 'selected' : ''}>${this.escapeHtml(c)}</option>`).join('')}
            </select>
            <input type="text" id="tx-filter-search" class="form-control" placeholder="Tìm ghi chú, nguồn..." value="${this.escapeHtml(this.txFilter.search)}" style="width: auto; flex: 1 1 150px; min-width: 130px; height: 32px; padding: 4px 10px; font-size: 0.77rem;">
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
      const pos = e.target.selectionStart || 0;
      this.txFilter.search = e.target.value || '';
      this.renderPersonalDailyArea(container);
      const nextInp = container.querySelector('#tx-filter-search');
      if (nextInp) {
        nextInp.focus();
        try { nextInp.setSelectionRange(pos, pos); } catch (_) {}
      }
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
          <div class="finance-kpi-value">${this.formatPersonalSummaryMoney(pStats.totalCost)}</div>
          <div class="finance-kpi-sub">${activeAssets.length} khoản đầu tư đang hoạt động</div>
        </div>
        <div class="finance-kpi-card kpi-green">
          <div class="finance-kpi-label"><span>Giá trị hiện tại</span><i class="fa-solid fa-sack-dollar" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--primary);">${this.formatPersonalSummaryMoney(pStats.totalCurrentValue)}</div>
          <div class="finance-kpi-sub">Bao gồm lãi tiết kiệm tạm tính & thị giá</div>
        </div>
        <div class="finance-kpi-card ${pStats.totalProfit >= 0 ? 'kpi-green' : 'kpi-red'}">
          <div class="finance-kpi-label"><span>Lãi / Lỗ dự kiến</span><i class="fa-solid fa-percent"></i></div>
          <div class="finance-kpi-value" style="color: ${pStats.totalProfit >= 0 ? 'var(--success)' : 'var(--danger)'};">
            ${this.formatPersonalSummaryMoney(pStats.totalProfit, pStats.totalProfit >= 0 ? '+' : '')}
          </div>
          <div class="finance-kpi-sub">Hiệu suất: <strong>${this.personalAmountsVisible ? `${pStats.roiPct >= 0 ? '+' : ''}${pStats.roiPct.toFixed(2)}%` : '•••%'}</strong></div>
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
  getCampaignItemsNormalized(cmp) {
    if (!cmp) return [];
    if (Array.isArray(cmp.items) && cmp.items.length > 0) {
      return cmp.items.map((it) => ({
        unitName: it.unitName || '',
        monthlyFee: Number(it.monthlyFee) || 0,
        months: Number(it.months) || 0,
        expectedAmount: Number(it.expectedAmount) || (Number(it.monthlyFee) || 0) * (Number(it.months) || 0),
        fromDate: it.fromDate || '',
        toDate: it.toDate || '',
        signer: it.signer || '',
        voucherStatus: it.voucherStatus || 'Đủ số liệu - Chưa ký',
        note: it.note || '',
      }));
    }
    const quota = Number(cmp.amountPerPerson) || 0;
    return (cmp.members || []).map((mName) => ({
      unitName: mName,
      monthlyFee: quota,
      months: 1,
      expectedAmount: quota,
      fromDate: '',
      toDate: cmp.dueDate || '',
      signer: '',
      voucherStatus: 'Đã ký xác nhận',
      note: '',
    }));
  }

  renderFundTab(container) {
    const area = (this.activeFundArea && this.activeFundArea !== 'utilities') ? this.activeFundArea : 'overview';
    const prevWrap = container.querySelector('#cmp-members-table-wrap');
    const prevCmpId = this._lastRenderedCampaignId || '';
    const savedTableScrollTop = prevWrap ? prevWrap.scrollTop : 0;
    const savedTableScrollLeft = prevWrap ? prevWrap.scrollLeft : 0;
    const savedWinScrollY = window.scrollY;

    const ledgerStats = this.computeFundLedgerStats();
    const sortedEntries = this.getSortedCampaignEntries();
    const campaigns = sortedEntries.map((e) => e.cmp);
    const pendingCampaignCount = sortedEntries.filter((e) => !e.isDone).length;
    if (!campaigns.some((c) => c.id === this.selectedCampaignId)) {
      this.selectedCampaignId = campaigns[0]?.id || '';
    }

    container.innerHTML = `
      <div class="finance-fund-subbar">
        <div class="finance-fund-tabs">
          <button type="button" class="button ${area === 'overview' ? 'button-primary' : 'button-outline'} button-sm" data-fund-area="overview">
            <i class="fa-solid fa-chart-pie"></i> 1. Tổng quan & Tài khoản Quỹ
          </button>
          <button type="button" class="button ${area === 'campaigns' ? 'button-primary' : 'button-outline'} button-sm" data-fund-area="campaigns">
            <i class="fa-solid fa-clipboard-list"></i> 2. Đợt Thu Phí / Quỹ (${pendingCampaignCount}/${campaigns.length})
          </button>
          <button type="button" class="button ${area === 'ledger' ? 'button-primary' : 'button-outline'} button-sm" data-fund-area="ledger">
            <i class="fa-solid fa-book"></i> 3. Sổ Nhật ký Thu - Chi (${(this.fundData.fund_ledger || []).length})
          </button>
        </div>

        <div class="finance-fund-actions">
          <button type="button" id="btn-unit-lookup" class="button button-outline button-sm" style="color: #7c3aed; border-color: #ddd6fe; min-width: 46px; padding: 6px 14px; font-size: 0.95rem; justify-content: center;" title="Tra cứu đơn vị (đã nộp, còn nợ & xuất Excel)">
            <i class="fa-solid fa-magnifying-glass-dollar"></i>
          </button>
          <button type="button" id="btn-fund-settings" class="button button-outline button-sm" style="color: #475569; border-color: #cbd5e1; min-width: 46px; padding: 6px 14px; font-size: 0.95rem; justify-content: center;" title="Cài đặt thông tin chung: Tên dự án, đơn vị, người lập phiếu, thủ quỹ...">
            <i class="fa-solid fa-gear"></i>
          </button>
          <button type="button" id="btn-export-fund-excel" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc; min-width: 46px; padding: 6px 14px; font-size: 0.95rem; justify-content: center;" title="Xuất toàn bộ Sổ Quỹ & Nhật ký Thu-Chi ra Excel">
            <i class="fa-solid fa-file-excel"></i>
          </button>
        </div>
      </div>

      <div id="fund-area-body"></div>
    `;

    container.querySelectorAll('[data-fund-area]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.activeFundArea = btn.getAttribute('data-fund-area') || 'overview';
        this.renderFundTab(container);
      });
    });

    container.querySelector('#btn-unit-lookup')?.addEventListener('click', () => this.openUnitLookupModal(container));
    container.querySelector('#btn-fund-settings')?.addEventListener('click', () => this.openFundSettingsModal(container));
    container.querySelector('#btn-export-fund-excel')?.addEventListener('click', () => this.openExportFundModal());

    const bodyEl = container.querySelector('#fund-area-body');
    if (area === 'overview') {
      this.renderFundOverviewArea(bodyEl, ledgerStats, container);
    } else if (area === 'campaigns') {
      this.renderFundCampaignsArea(bodyEl, container);
      const nextWrap = container.querySelector('#cmp-members-table-wrap');
      if (nextWrap && prevCmpId && prevCmpId === this.selectedCampaignId) {
        nextWrap.scrollTop = savedTableScrollTop;
        nextWrap.scrollLeft = savedTableScrollLeft;
      }
      this._lastRenderedCampaignId = this.selectedCampaignId;
    } else if (area === 'utilities') {
      renderUtilitiesArea(this, bodyEl, container);
    } else {
      this.renderFundLedgerArea(bodyEl, ledgerStats, container);
    }
    if (window.scrollY !== savedWinScrollY) {
      window.scrollTo(window.scrollX, savedWinScrollY);
    }
  }

  renderFundOverviewArea(bodyEl, ledgerStats, tabContainer) {
    const accounts = ledgerStats.accounts || [];
    const ledger = this.fundData.fund_ledger || [];
    const totalIncome = ledgerStats.totalReceipts;
    const totalExpense = ledgerStats.totalExpenses;

    // Tổng hợp nguồn thu theo danh mục
    const incomeCatMap = new Map();
    FUND_INCOME_CATEGORIES.forEach((cat) => incomeCatMap.set(cat, { count: 0, amount: 0 }));
    ledger.filter((t) => t.type === 'Thu').forEach((t) => {
      const k = t.category || 'Lãi tiền gửi & Thu khác';
      if (!incomeCatMap.has(k)) incomeCatMap.set(k, { count: 0, amount: 0 });
      const row = incomeCatMap.get(k);
      row.count += 1;
      row.amount += Number(t.amount) || 0;
    });

    // Tổng hợp chi tiêu theo danh mục + hạn mức ngân sách
    const budgets = this.fundData.fund_budgets || {};
    const expCatMap = new Map();
    FUND_EXPENSE_CATEGORIES.forEach((cat) => {
      expCatMap.set(cat, { budget: Number(budgets[cat]) || 0, spent: 0, count: 0 });
    });
    ledger.filter((t) => t.type === 'Chi').forEach((t) => {
      const k = t.category || 'Chi khác / Tạm ứng';
      if (!expCatMap.has(k)) expCatMap.set(k, { budget: Number(budgets[k]) || 0, spent: 0, count: 0 });
      const row = expCatMap.get(k);
      row.count += 1;
      row.spent += Number(t.amount) || 0;
    });

    // Tổng hợp Quỹ đang phải thu từ các đợt thu phí / quỹ
    const campaignReceivables = this.getSortedCampaignEntries().map(({ cmp, stats: cst, isDone, index }) => ({
      id: cmp.id,
      name: cmp.name,
      projectName: cmp.projectName,
      dueDate: cmp.dueDate,
      unitCount: cst.totalMembers,
      paidUnits: cst.paidCount,
      expected: cst.totalExpected,
      collected: cst.totalPaid,
      remaining: cst.remaining,
      pct: cst.pct,
      isDone,
      index,
    }));
    const showAllCmp = Boolean(this.overviewShowAllCampaigns);
    const visibleReceivables = showAllCmp ? campaignReceivables : campaignReceivables.filter((c) => !c.isDone);
    const totalReceivable = campaignReceivables.reduce((s, c) => s + c.remaining, 0);

    bodyEl.innerHTML = `
      <div class="finance-kpi-grid">
        <div class="finance-kpi-card kpi-green" style="background: linear-gradient(135deg, var(--bg-card) 0%, var(--success-subtle) 100%);">
          <div class="finance-kpi-label"><span>TỔNG SỐ DƯ QUỸ & NGÂN HÀNG</span><i class="fa-solid fa-vault" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--success); font-size: 1.38rem;">${this.formatMoney(ledgerStats.currentBalance)}</div>
          <div class="finance-kpi-sub">${accounts.length} tài khoản quỹ đang quản lý</div>
        </div>
        <div class="finance-kpi-card kpi-amber" style="background: linear-gradient(135deg, var(--bg-card) 0%, var(--warning-subtle) 100%);">
          <div class="finance-kpi-label"><span>QUỸ ĐANG PHẢI THU</span><i class="fa-solid fa-hand-holding-dollar" style="color: var(--warning);"></i></div>
          <div class="finance-kpi-value" style="color: #d97706; font-size: 1.38rem;">${this.formatMoney(totalReceivable)}</div>
          <div class="finance-kpi-sub">${campaignReceivables.length} đợt thu • Dự kiến tổng sau thu: <strong>${this.formatMoney(ledgerStats.currentBalance + totalReceivable)}</strong></div>
        </div>
        <div class="finance-kpi-card kpi-green">
          <div class="finance-kpi-label"><span>TỔNG THU TRONG KỲ</span><i class="fa-solid fa-circle-plus" style="color: var(--success);"></i></div>
          <div class="finance-kpi-value" style="color: var(--success);">+${this.formatMoney(totalIncome)}</div>
          <div class="finance-kpi-sub">${ledger.filter((t) => t.type === 'Thu').length} giao dịch thu</div>
        </div>
        <div class="finance-kpi-card kpi-red">
          <div class="finance-kpi-label"><span>TỔNG CHI TRONG KỲ</span><i class="fa-solid fa-circle-minus" style="color: var(--danger);"></i></div>
          <div class="finance-kpi-value" style="color: var(--danger);">-${this.formatMoney(totalExpense)}</div>
          <div class="finance-kpi-sub">${ledger.filter((t) => t.type === 'Chi').length} giao dịch chi</div>
        </div>
      </div>

      <!-- Bảng Quỹ Đang Phải Thu theo Đợt thu -->
      <div class="finance-card" style="margin-bottom: 16px;">
        <div class="finance-card-header" style="flex-wrap: wrap; gap: 8px;">
          <h3 class="finance-card-title"><i class="fa-solid fa-hourglass-half" style="color: #d97706;"></i> Quỹ Đang Phải Thu (Công nợ các Đợt thu phí)</h3>
          <div style="display: flex; align-items: center; gap: 12px; flex-wrap: wrap;">
            <label style="display: inline-flex; align-items: center; gap: 6px; font-size: 0.78rem; color: var(--text-secondary); cursor: pointer; user-select: none;">
              <input type="checkbox" id="chk-overview-all-cmp" ${showAllCmp ? 'checked' : ''} style="width: 15px; height: 15px; cursor: pointer;">
              <span>Tất cả (${campaignReceivables.length})</span>
            </label>
            <button type="button" id="btn-goto-campaigns" class="button button-outline button-sm" style="color: var(--primary); border-color: var(--primary);">
              <i class="fa-solid fa-arrow-right"></i> Quản lý Đợt thu phí
            </button>
          </div>
        </div>
        <div class="finance-table-wrap" style="max-height: 300px; overflow-y: auto;">
          <table class="finance-table">
            <thead style="position: sticky; top: 0; z-index: 2; background: var(--bg-card-subtle);">
              <tr>
                <th style="width: 240px; min-width: 180px; max-width: 260px;">Đợt thu phí / Quỹ</th>
                <th>Dự án</th>
                <th style="white-space: nowrap;">Hạn thu</th>
                <th style="text-align: center; white-space: nowrap;">Đơn vị</th>
                <th style="text-align: right; white-space: nowrap;">Phải thu chuẩn</th>
                <th style="text-align: right; white-space: nowrap;">Đã thu</th>
                <th style="text-align: right; white-space: nowrap;">Còn phải thu</th>
                <th style="text-align: center; white-space: nowrap;">Tiến độ</th>
                <th style="text-align: center; white-space: nowrap;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${visibleReceivables.length === 0 ? `
                <tr><td colspan="9" style="text-align: center; padding: 20px; color: var(--text-muted);">${campaignReceivables.length === 0 ? 'Không có đợt thu nào đang theo dõi.' : 'Tất cả các đợt thu đều đã hoàn thành 100%! Tích chọn "Tất cả" để xem lại.'}</td></tr>
              ` : visibleReceivables.map((c) => `
                <tr style="${c.isDone ? 'opacity: 0.76;' : ''}">
                  <td style="max-width: 250px; white-space: normal; word-break: break-word;"><strong>${this.escapeHtml(c.name)}</strong></td>
                  <td style="color: var(--text-muted); white-space: nowrap;">${this.escapeHtml(c.projectName || '—')}</td>
                  <td style="white-space: nowrap;">${this.formatDateVN(c.dueDate)}</td>
                  <td style="text-align: center; white-space: nowrap;"><strong>${c.paidUnits}/${c.unitCount}</strong></td>
                  <td style="text-align: right; font-weight: 600; white-space: nowrap;">${this.formatMoney(c.expected)}</td>
                  <td style="text-align: right; font-weight: 600; color: var(--success); white-space: nowrap;">${this.formatMoney(c.collected)}</td>
                  <td style="text-align: right; font-weight: 800; white-space: nowrap; color: ${c.remaining > 0 ? '#d97706' : 'var(--success)'};">${this.formatMoney(c.remaining)}</td>
                  <td style="text-align: center; white-space: nowrap;"><span class="fin-badge ${c.pct >= 100 ? 'fin-badge-success' : 'fin-badge-warning'}">${c.pct}%</span></td>
                  <td style="text-align: center; white-space: nowrap;">
                    <button type="button" class="button button-primary button-sm btn-open-cmp-detail" data-cmp-id="${c.id}">Chi tiết / Thu</button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <!-- Bảng Quản lý Tài khoản / Quỹ -->
      <div class="finance-card" style="margin-bottom: 16px;">
        <div class="finance-card-header">
          <h3 class="finance-card-title"><i class="fa-solid fa-building-columns" style="color: var(--primary);"></i> Quản lý Tài khoản Ngân hàng, Quỹ Tiền mặt & Sổ Tiết kiệm</h3>
          <button type="button" id="btn-add-fund-account" class="button button-primary button-sm">
            <i class="fa-solid fa-plus"></i> Thêm Tài khoản / Quỹ
          </button>
        </div>
        <div class="finance-table-wrap">
          <table class="finance-table">
            <thead>
              <tr>
                <th>Mã TK</th>
                <th>Tên Quỹ / Ngân hàng</th>
                <th>Loại hình</th>
                <th>Số TK / Số sổ</th>
                <th style="text-align: right;">Đầu kỳ</th>
                <th style="text-align: right;">Tổng Thu / Nhận</th>
                <th style="text-align: right;">Tổng Chi / Chuyển</th>
                <th style="text-align: right;">Số dư hiện tại</th>
                <th>Ghi chú</th>
              </tr>
            </thead>
            <tbody>
              ${accounts.map((a) => `
                <tr>
                  <td><span class="fin-badge fin-badge-info">${this.escapeHtml(a.code || a.id)}</span></td>
                  <td><strong>${this.escapeHtml(a.name)}</strong></td>
                  <td>${this.escapeHtml(a.type)}</td>
                  <td style="color: var(--text-muted);">${this.escapeHtml(a.accountNo || '—')}</td>
                  <td style="text-align: right;">${this.formatMoney(a.openingBalance)}</td>
                  <td style="text-align: right; color: var(--success); font-weight: 600;">+${this.formatMoney(a.inflow)}</td>
                  <td style="text-align: right; color: var(--danger); font-weight: 600;">-${this.formatMoney(a.outflow)}</td>
                  <td style="text-align: right; font-weight: 800; color: var(--primary);">${this.formatMoney(a.currentBalance)}</td>
                  <td style="color: var(--text-muted); font-size: 0.75rem;">${this.escapeHtml(a.note || '—')}</td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>

      <!-- 2 Bảng Tổng hợp theo Danh mục Thu & Chi -->
      <div class="finance-two-col">
        ${(() => {
          const incomeRows = Array.from(incomeCatMap.entries())
            .filter(([, st]) => st.count > 0 || st.amount > 0)
            .sort((a, b) => b[1].amount - a[1].amount);
          const incomeTotalCount = incomeRows.reduce((s, [, st]) => s + st.count, 0);

          const expenseRows = Array.from(expCatMap.entries())
            .filter(([, st]) => st.count > 0 || st.spent > 0 || st.budget > 0)
            .sort((a, b) => b[1].spent - a[1].spent);
          const expenseTotalCount = expenseRows.reduce((s, [, st]) => s + st.count, 0);

          return `
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-arrow-down-to-bracket" style="color: var(--success);"></i> Tổng hợp Nguồn Thu theo Danh mục</h3>
          </div>
          <div class="finance-table-wrap">
            <table class="finance-table">
              <thead>
                <tr>
                  <th>Danh mục khoản thu</th>
                  <th style="text-align: center;">Số GD</th>
                  <th style="text-align: right;">Tổng thu (VNĐ)</th>
                  <th style="text-align: right;">Tỷ trọng</th>
                </tr>
              </thead>
              <tbody>
                ${incomeRows.length === 0 ? `
                  <tr><td colspan="4" style="text-align: center; padding: 18px; color: var(--text-muted);">Chưa có khoản thu nào.</td></tr>
                ` : incomeRows.map(([cat, st]) => {
                  const pct = totalIncome > 0 ? ((st.amount / totalIncome) * 100).toFixed(1) : '0.0';
                  return `
                    <tr>
                      <td><strong>${this.escapeHtml(cat)}</strong></td>
                      <td style="text-align: center;">${st.count}</td>
                      <td style="text-align: right; font-weight: 700; color: var(--success);">${this.formatMoney(st.amount)}</td>
                      <td style="text-align: right; color: var(--text-muted);">${pct}%</td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
              ${incomeRows.length > 0 ? `
                <tfoot>
                  <tr style="background: var(--bg-card-subtle); font-weight: 800;">
                    <td>TỔNG CỘNG</td>
                    <td style="text-align: center;">${incomeTotalCount}</td>
                    <td style="text-align: right; color: var(--success);">${this.formatMoney(totalIncome)}</td>
                    <td style="text-align: right;">100%</td>
                  </tr>
                </tfoot>
              ` : ''}
            </table>
          </div>
        </div>

        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-arrow-up-from-bracket" style="color: var(--danger);"></i> Tổng hợp Khoản Chi theo Danh mục</h3>
          </div>
          <div class="finance-table-wrap">
            <table class="finance-table">
              <thead>
                <tr>
                  <th>Danh mục khoản chi</th>
                  <th style="text-align: center;">Số GD</th>
                  <th style="text-align: right;">Tổng chi (VNĐ)</th>
                  <th style="text-align: right;">Tỷ trọng</th>
                </tr>
              </thead>
              <tbody>
                ${expenseRows.length === 0 ? `
                  <tr><td colspan="4" style="text-align: center; padding: 18px; color: var(--text-muted);">Chưa có khoản chi nào.</td></tr>
                ` : expenseRows.map(([cat, st]) => {
                  const pct = totalExpense > 0 ? ((st.spent / totalExpense) * 100).toFixed(1) : '0.0';
                  const over = st.budget > 0 && st.spent > st.budget;
                  return `
                    <tr>
                      <td>
                        <strong>${this.escapeHtml(cat)}</strong>
                        ${st.budget > 0 ? `<div style="font-size: 0.72rem; color: ${over ? 'var(--danger)' : 'var(--text-muted)'};">Hạn mức: ${this.formatMoney(st.budget)} • Còn lại: ${this.formatMoney(st.budget - st.spent)}</div>` : ''}
                      </td>
                      <td style="text-align: center;">${st.count}</td>
                      <td style="text-align: right; font-weight: 700; color: var(--danger);">${this.formatMoney(st.spent)}</td>
                      <td style="text-align: right; color: var(--text-muted);">${pct}%</td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
              ${expenseRows.length > 0 ? `
                <tfoot>
                  <tr style="background: var(--bg-card-subtle); font-weight: 800;">
                    <td>TỔNG CỘNG</td>
                    <td style="text-align: center;">${expenseTotalCount}</td>
                    <td style="text-align: right; color: var(--danger);">${this.formatMoney(totalExpense)}</td>
                    <td style="text-align: right;">100%</td>
                  </tr>
                </tfoot>
              ` : ''}
            </table>
          </div>
        </div>
          `;
        })()}
      </div>
    `;

    bodyEl.querySelector('#chk-overview-all-cmp')?.addEventListener('change', (e) => {
      this.overviewShowAllCampaigns = Boolean(e.target.checked);
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#btn-goto-campaigns')?.addEventListener('click', () => {
      this.activeFundArea = 'campaigns';
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelectorAll('.btn-open-cmp-detail').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.selectedCampaignId = btn.getAttribute('data-cmp-id') || '';
        this.activeFundArea = 'campaigns';
        this.renderFundTab(tabContainer);
      });
    });

    bodyEl.querySelector('#btn-add-fund-account')?.addEventListener('click', () => this.openAddFundAccountModal(tabContainer));
    bodyEl.querySelectorAll('.btn-edit-budget').forEach((btn) => {
      btn.addEventListener('click', () => {
        const cat = btn.getAttribute('data-cat') || '';
        const cur = Number(this.fundData.fund_budgets?.[cat]) || 0;
        const val = prompt(`Nhập hạn mức ngân sách (VNĐ) cho danh mục "${cat}":`, String(cur));
        if (val === null) return;
        if (!this.fundData.fund_budgets) this.fundData.fund_budgets = {};
        this.fundData.fund_budgets[cat] = this.parseFormattedNumber(val);
        this.saveFundLocal();
        this.renderFundTab(tabContainer);
      });
    });
  }

  renderFundCampaignsArea(bodyEl, tabContainer) {
    const campaignEntries = this.getSortedCampaignEntries();
    const pendingCount = campaignEntries.filter((e) => !e.isDone).length;
    const totalCount = campaignEntries.length;
    const showAll = Boolean(this.campaignsShowAll);
    const visibleEntries = showAll ? campaignEntries : campaignEntries.filter((e) => !e.isDone);
    const visibleCampaigns = visibleEntries.map((e) => e.cmp);
    const allCampaigns = campaignEntries.map((e) => e.cmp);

    if (!visibleCampaigns.some((c) => c.id === this.selectedCampaignId)) {
      this.selectedCampaignId = visibleCampaigns[0]?.id || allCampaigns[0]?.id || '';
    }
    const activeCampaign = allCampaigns.find((c) => c.id === this.selectedCampaignId) || null;

    bodyEl.innerHTML = `
      <div class="finance-split-grid">
        <!-- Cột trái: Danh sách Đợt thu & Nhập/Tạo đợt thu -->
        <div class="finance-card">
          <div class="finance-card-header" style="flex-direction: column; align-items: stretch; gap: 10px;">
            <div style="display: flex; justify-content: space-between; align-items: center; gap: 8px; width: 100%;">
              <h3 class="finance-card-title"><i class="fa-solid fa-bullhorn" style="color: var(--primary);"></i> Đợt Thu Phí (${pendingCount}/${totalCount})</h3>
              <label style="display: inline-flex; align-items: center; gap: 5px; font-size: 0.78rem; color: var(--text-secondary); cursor: pointer; user-select: none; white-space: nowrap;">
                <input type="checkbox" id="chk-cmp-show-all" ${showAll ? 'checked' : ''} style="width: 15px; height: 15px; cursor: pointer;">
                <span>Tất cả</span>
              </label>
            </div>
            <div style="display: grid; grid-template-columns: repeat(5, minmax(0, 1fr)); gap: 6px; width: 100%;">
              <button type="button" id="btn-export-cmp-summary" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7; justify-content: center; padding: 6px 0; font-size: 0.85rem;" title="Xuất Bảng tổng hợp các đợt thu quỹ theo mẫu">
                <i class="fa-solid fa-table"></i>
              </button>
              <button type="button" id="btn-dl-campaign-tpl" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7; justify-content: center; padding: 6px 0; font-size: 0.85rem;" title="Tải file Excel mẫu chuẩn để gửi điền hoặc nhập đợt thu phí mới">
                <i class="fa-solid fa-file-arrow-down"></i>
              </button>
              <button type="button" id="btn-open-new-campaign" class="button button-primary button-sm" style="justify-content: center; padding: 6px 0; font-size: 0.85rem;" title="Tạo đợt thu phí / quỹ mới (nhập tay hoặc tải lên từ Excel)">
                <i class="fa-solid fa-plus"></i>
              </button>
              <button type="button" id="btn-edit-cmp" class="button button-outline button-sm" style="color: #475569; border-color: #cbd5e1; justify-content: center; padding: 6px 0; font-size: 0.85rem;" title="Sửa đợt thu đang chọn" ${activeCampaign ? '' : 'disabled'}>
                <i class="fa-solid fa-pen-to-square"></i>
              </button>
              <button type="button" id="btn-delete-cmp" class="button button-outline button-sm" style="color: var(--danger); border-color: #fecaca; justify-content: center; padding: 6px 0; font-size: 0.85rem;" title="Xóa đợt thu đang chọn" ${activeCampaign ? '' : 'disabled'}>
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          </div>

          <div style="display: flex; flex-direction: column; gap: 10px;">
            ${visibleEntries.length === 0 ? `
              <div style="text-align: center; padding: 24px; color: var(--text-muted); font-size: 0.82rem;">
                ${totalCount === 0 ? 'Chưa có đợt thu nào. Hãy bấm <strong>Tạo đợt</strong> hoặc <strong>Nhập Excel</strong>.' : 'Tất cả đợt thu đã hoàn thành 100%! Tích chọn <strong>Tất cả</strong> để xem lại.'}
              </div>
            ` : visibleEntries.map(({ cmp, stats, isDone }) => {
              const isAct = cmp.id === this.selectedCampaignId;
              const badgeCls = isDone ? 'fin-badge-success' : 'fin-badge-info';

              return `
                <div class="fund-campaign-card ${isAct ? 'active' : ''}" data-cmp-id="${cmp.id}" style="${isDone ? 'opacity: 0.78;' : ''}">
                  <div style="display: flex; justify-content: space-between; align-items: flex-start; gap: 8px;">
                    <strong style="font-size: 0.85rem; color: var(--text-main);">${this.escapeHtml(cmp.name)}</strong>
                    <span class="fin-badge ${badgeCls}">${stats.pct}%</span>
                  </div>
                  <div style="font-size: 0.73rem; color: var(--text-muted); margin-top: 3px;">
                    ${cmp.projectName ? `Dự án: <strong>${this.escapeHtml(cmp.projectName)}</strong> • ` : ''}Hạn: ${this.formatDateVN(cmp.dueDate)}
                  </div>
                  <div class="fund-progress-track">
                    <div class="fund-progress-fill" style="width: ${stats.pct}%;"></div>
                  </div>
                  <div style="display: flex; flex-direction: column; gap: 2px; font-size: 0.74rem;">
                    <div>Đã nộp đủ: <strong>${stats.paidCount}/${stats.totalMembers}</strong> đơn vị</div>
                    <div>Đã thu: <strong style="color: var(--success); white-space: nowrap;">${this.formatMoney(stats.totalPaid)}</strong> / <span style="font-weight: 600; white-space: nowrap;">${this.formatMoney(stats.totalExpected)}</span></div>
                    <div>Đã chi: <strong style="color: var(--danger); white-space: nowrap;">${this.formatMoney(stats.totalSpent)}</strong> • Còn lại: <strong style="color: ${stats.netRemaining >= 0 ? 'var(--primary)' : 'var(--danger)'}; white-space: nowrap;">${this.formatMoney(stats.netRemaining)}</strong></div>
                  </div>
                </div>
              `;
            }).join('')}
          </div>
        </div>

        <!-- Cột phải: Chi tiết Đợt thu đang chọn -->
        <div class="finance-card">
          ${activeCampaign ? this.renderCampaignMembersPanel(activeCampaign) : `
            <div style="padding: 40px; text-align: center; color: var(--text-muted);">Hãy chọn một đợt thu quỹ bên trái để theo dõi danh sách đóng góp, trạng thái ký phiếu và xuất Phiếu Thu.</div>
          `}
        </div>
      </div>
    `;

    bodyEl.querySelectorAll('.fund-campaign-card').forEach((card) => {
      card.addEventListener('click', () => {
        this.selectedCampaignId = card.getAttribute('data-cmp-id') || '';
        this.renderFundTab(tabContainer);
      });
    });

    bodyEl.querySelector('#chk-cmp-show-all')?.addEventListener('change', (e) => {
      this.campaignsShowAll = Boolean(e.target.checked);
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#btn-export-cmp-summary')?.addEventListener('click', () => openExportAllocationSummaryModal(this, { selectAllCampaigns: true }));
    bodyEl.querySelector('#btn-dl-campaign-tpl')?.addEventListener('click', () => this.downloadCampaignTemplateExcel());
    bodyEl.querySelector('#btn-open-new-campaign')?.addEventListener('click', () => this.openCreateCampaignModal(tabContainer));

    bodyEl.querySelectorAll('.btn-record-receipt').forEach((btn) => {
      btn.addEventListener('click', () => {
        const memberName = btn.getAttribute('data-member') || '';
        const remaining = Number(btn.getAttribute('data-remaining') || 0);
        if (activeCampaign) {
          this.openRecordReceiptModal(activeCampaign, memberName, remaining, tabContainer);
        }
      });
    });

    bodyEl.querySelector('#btn-add-cmp-unit')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.openAddCampaignItemModal(activeCampaign, tabContainer);
      }
    });
    bodyEl.querySelector('#btn-cmp-attachments')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.openCampaignAttachmentsModal(activeCampaign, tabContainer);
      }
    });
    bodyEl.querySelector('#btn-export-cmp-excel')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.exportCampaignToExcel(activeCampaign);
      }
    });
    bodyEl.querySelector('#btn-export-cmp-thuchi')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.openExportCampaignThuChiModal(activeCampaign);
      }
    });
    bodyEl.querySelector('#btn-expand-cmp-table')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.openExpandedCampaignTableModal(activeCampaign, tabContainer);
      }
    });
    bodyEl.querySelector('#btn-edit-cmp')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.openEditCampaignModal(activeCampaign, tabContainer);
      }
    });
    bodyEl.querySelector('#btn-delete-cmp')?.addEventListener('click', () => {
      if (activeCampaign) {
        this.deleteCampaign(activeCampaign.id, tabContainer);
      }
    });

    bodyEl.querySelectorAll('.btn-edit-cmp-item').forEach((btn) => {
      btn.addEventListener('click', () => {
        const unitName = btn.getAttribute('data-member') || '';
        if (activeCampaign) {
          this.openEditCampaignItemModal(activeCampaign, unitName, tabContainer);
        }
      });
    });

    bodyEl.querySelectorAll('.btn-print-receipt').forEach((btn) => {
      btn.addEventListener('click', () => {
        const receiptId = btn.getAttribute('data-receipt-id') || '';
        const rec = (this.fundData.fund_receipts || []).find((r) => r.id === receiptId);
        if (rec) this.openReceiptPreviewModal(rec, activeCampaign, tabContainer);
      });
    });

    bodyEl.querySelectorAll('.btn-undo-receipt').forEach((btn) => {
      btn.addEventListener('click', () => {
        const receiptId = btn.getAttribute('data-receipt-id') || '';
        this.undoCampaignReceipt(receiptId, tabContainer);
      });
    });

    bodyEl.querySelectorAll('.cmp-unit-row').forEach((row) => {
      row.style.cursor = 'pointer';
      row.addEventListener('click', () => {
        const uName = row.getAttribute('data-unit-name') || '';
        this.selectedCampaignUnitName = uName;
        bodyEl.querySelectorAll('.cmp-unit-row').forEach((r) => {
          const active = r.getAttribute('data-unit-name') === uName;
          r.style.backgroundColor = active ? 'rgba(59, 130, 246, 0.14)' : '';
          r.style.outline = active ? '1.5px solid var(--primary)' : '';
          r.style.outlineOffset = active ? '-1px' : '';
        });
      });
    });

    bodyEl.querySelector('#btn-cmp-manage-expenses')?.addEventListener('click', () => {
      if (activeCampaign) this.openExportCampaignThuChiModal(activeCampaign, { linkOnly: true, tabContainer });
    });

    bodyEl.querySelectorAll('.btn-cmp-edit-expense').forEach((btn) => {
      btn.addEventListener('click', () => {
        const txId = btn.getAttribute('data-tx-id') || '';
        if (txId) this.openEditFundLedgerModal(txId, tabContainer);
      });
    });

    let noteTooltip = document.getElementById('maio-fin-note-tooltip');
    if (!noteTooltip) {
      noteTooltip = document.createElement('div');
      noteTooltip.id = 'maio-fin-note-tooltip';
      noteTooltip.style.cssText = 'position:fixed;z-index:99999;display:none;max-width:340px;padding:8px 11px;border-radius:8px;background:#1e293b;color:#f8fafc;font-size:0.78rem;line-height:1.45;box-shadow:0 8px 24px rgba(15,23,42,0.28);pointer-events:none;white-space:pre-wrap;word-break:break-word;';
      document.body.appendChild(noteTooltip);
    }

    const positionNoteTooltip = (e) => {
      const offset = 14;
      const rect = noteTooltip.getBoundingClientRect();
      let left = e.clientX + offset;
      let top = e.clientY + offset;
      if (left + rect.width > window.innerWidth - 10) {
        left = Math.max(10, e.clientX - rect.width - offset);
      }
      if (top + rect.height > window.innerHeight - 10) {
        top = Math.max(10, e.clientY - rect.height - offset);
      }
      noteTooltip.style.left = `${left}px`;
      noteTooltip.style.top = `${top}px`;
    };

    bodyEl.querySelectorAll('.cmp-unit-row.has-cmp-note').forEach((row) => {
      row.addEventListener('mouseenter', (e) => {
        const noteText = row.getAttribute('data-cmp-note') || '';
        if (!noteText) return;
        noteTooltip.textContent = noteText;
        noteTooltip.style.display = 'block';
        positionNoteTooltip(e);
      });
      row.addEventListener('mousemove', (e) => {
        if (noteTooltip.style.display === 'block') positionNoteTooltip(e);
      });
      row.addEventListener('mouseleave', () => {
        noteTooltip.style.display = 'none';
      });
    });

    if (document.getElementById('finance-expanded-cmp-modal') && activeCampaign) {
      this.openExpandedCampaignTableModal(activeCampaign, tabContainer);
    }
  }

  undoCampaignReceipt(receiptId, tabContainer) {
    const rec = (this.fundData.fund_receipts || []).find((r) => r.id === receiptId);
    if (!rec) return;
    const isAutoLedger = String(rec.ledgerId || '').startsWith('FL-REC-');
    const msg = isAutoLedger
      ? `Hoàn lại phiếu thu ${rec.receiptNo} (${this.formatMoney(rec.amount)}) của "${rec.memberName}"?\n\nGiao dịch thu tương ứng trong Sổ Nhật ký cũng sẽ được gỡ bỏ để hoàn lại số dư Quỹ.`
      : `Hoàn lại phiếu thu ${rec.receiptNo} (${this.formatMoney(rec.amount)}) của "${rec.memberName}"?\n\nKhoản thu trong Sổ Nhật ký vẫn được giữ nguyên để bạn chọn lại vào đúng đơn vị / đợt thu.`;
    if (!confirm(msg)) return;

    this.fundData.fund_receipts = (this.fundData.fund_receipts || []).filter((r) => r.id !== receiptId);
    if (isAutoLedger && rec.ledgerId) {
      this.fundData.fund_ledger = (this.fundData.fund_ledger || []).filter((tx) => tx.id !== rec.ledgerId);
    }
    this.saveFundLocal();
    if (tabContainer) this.renderFundTab(tabContainer);
    else this.render();
    this.showToast(`Đã hoàn lại phiếu thu ${rec.receiptNo} của ${rec.memberName}!`, 'info');
  }

  deleteCampaign(campaignId, tabContainer) {
    const cmp = (this.fundData.fund_campaigns || []).find((c) => c.id === campaignId);
    if (!cmp) return;
    const cmpReceipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaignId);
    if (
      !confirm(
        `Bạn có chắc chắn muốn xóa đợt thu "${cmp.name}"?\n\n${
          cmpReceipts.length > 0
            ? `Có ${cmpReceipts.length} phiếu thu liên quan cũng sẽ bị gỡ bỏ (các giao dịch đã có sẵn trong Sổ Nhật ký vẫn được giữ nguyên).`
            : 'Dữ liệu đợt thu này sẽ bị xóa khỏi danh sách.'
        }`
      )
    ) {
      return;
    }

    const autoLedgerIds = new Set(
      cmpReceipts.map((r) => r.ledgerId).filter((id) => String(id || '').startsWith('FL-REC-'))
    );
    this.fundData.fund_campaigns = (this.fundData.fund_campaigns || []).filter((c) => c.id !== campaignId);
    this.fundData.fund_receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId !== campaignId);
    if (autoLedgerIds.size > 0) {
      this.fundData.fund_ledger = (this.fundData.fund_ledger || []).filter((tx) => !autoLedgerIds.has(tx.id));
    }
    this.selectedCampaignId = this.fundData.fund_campaigns[0]?.id || '';
    this.saveFundLocal();
    if (tabContainer) this.renderFundTab(tabContainer);
    else this.render();
    this.showToast(`Đã xóa đợt thu "${cmp.name}"!`, 'info');
  }

  renderCampaignMembersPanel(campaign) {
    const items = this.getCampaignItemsNormalized(campaign);
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);

    const cmpStats = this.computeCampaignStats(campaign);
    const totalExpected = cmpStats.totalExpected;
    const totalCollected = cmpStats.totalPaid;
    const totalRemaining = cmpStats.remaining;
    const pct = cmpStats.pct;
    const totalSpent = cmpStats.totalSpent;
    const netRemaining = cmpStats.netRemaining;

    const attCount = Array.isArray(campaign.attachments) ? campaign.attachments.length : 0;

    return `
      <div class="finance-card-header" style="flex-wrap: wrap; gap: 8px;">
        <div style="flex: 1; min-width: 240px;">
          <h3 class="finance-card-title"><i class="fa-solid fa-users" style="color: var(--success);"></i> ${this.escapeHtml(campaign.name)}</h3>
          <div style="font-size: 0.75rem; color: var(--text-muted); margin-top: 2px;">
            Hạn hoàn thành: <strong>${this.formatDateVN(campaign.dueDate)}</strong>
          </div>
        </div>
        <div class="finance-card-header-actions" style="display: flex; gap: 6px; align-items: center; flex-wrap: wrap; min-width: 0; max-width: 100%;">
          <button type="button" id="btn-expand-cmp-table" class="button button-outline button-sm" title="Phóng to để xem toàn bộ bảng danh sách">
            <i class="fa-solid fa-up-right-and-down-left-from-center"></i> Phóng to
          </button>
          <button type="button" id="btn-cmp-attachments" class="button button-outline button-sm" style="color: #7c3aed; border-color: #ddd6fe; background: #f5f3ff;" title="Xem và tải tài liệu đính kèm của đợt thu lên Drive">
            <i class="fa-solid fa-paperclip"></i> Tài liệu (${attCount})
          </button>
          <button type="button" id="btn-export-cmp-excel" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc;" title="Xuất danh sách đợt thu này ra file Excel">
            <i class="fa-solid fa-file-excel"></i> Xuất danh sách
          </button>
          <button type="button" id="btn-export-cmp-thuchi" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7;" title="Xuất báo cáo Thu - Chi riêng cho đợt thu này ra Excel">
            <i class="fa-solid fa-scale-balanced"></i> Báo cáo Thu - Chi
          </button>
          <button type="button" id="btn-add-cmp-unit" class="button button-primary button-sm" style="background: var(--success); border-color: var(--success);">
            <i class="fa-solid fa-plus"></i> Thêm đơn vị
          </button>
        </div>
      </div>

      <!-- Thẻ tổng hợp tiến độ đợt thu theo mẫu báo cáo -->
      <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(130px, 1fr)); gap: 8px; margin-bottom: 10px;">
        <div style="background: var(--bg-card-subtle); padding: 7px 10px; border-radius: 8px; font-size: 0.76rem;">
          <div style="color: var(--text-muted);">Đơn vị tham gia</div>
          <strong style="font-size: 0.96rem;">${items.length} đơn vị</strong>
        </div>
        <div style="background: var(--bg-card-subtle); padding: 7px 10px; border-radius: 8px; font-size: 0.76rem;">
          <div style="color: var(--text-muted);">Tổng phải thu</div>
          <strong style="font-size: 0.96rem; color: var(--primary);">${this.formatMoney(totalExpected)}</strong>
        </div>
        <div style="background: var(--success-subtle); padding: 7px 10px; border-radius: 8px; font-size: 0.76rem;">
          <div style="color: var(--text-muted);">Đã thu thực tế (${pct}%)</div>
          <strong style="font-size: 0.96rem; color: var(--success);">${this.formatMoney(totalCollected)}</strong>
        </div>
        <div style="background: var(--danger-subtle); padding: 7px 10px; border-radius: 8px; font-size: 0.76rem;">
          <div style="color: var(--text-muted);">Còn phải thu</div>
          <strong style="font-size: 0.96rem; color: var(--danger);">${this.formatMoney(totalRemaining)}</strong>
        </div>
        <div style="background: #fff7ed; padding: 7px 10px; border-radius: 8px; font-size: 0.76rem; border: 1px solid #fed7aa;">
          <div style="color: #9a3412;">Đã chi (${cmpStats.spentCount} phiếu)</div>
          <strong style="font-size: 0.96rem; color: #c2410c;">${this.formatMoney(totalSpent)}</strong>
        </div>
        <div style="background: #eff6ff; padding: 7px 10px; border-radius: 8px; font-size: 0.76rem; border: 1px solid #bfdbfe;">
          <div style="color: #1e40af;">Còn lại (Thu - Chi)</div>
          <strong style="font-size: 0.96rem; color: ${netRemaining >= 0 ? '#1d4ed8' : '#dc2626'};">${this.formatMoney(netRemaining)}</strong>
        </div>
      </div>

      <div id="cmp-members-table-wrap" class="finance-table-wrap" style="max-height: calc(100vh - 410px); min-height: 260px; overflow: auto;">
        <table class="finance-table">
          <thead style="position: sticky; top: 0; z-index: 3; background: var(--bg-card-subtle);">
            <tr>
              <th>STT</th>
              <th>Đơn vị / Thành viên</th>
              <th style="text-align: right;">Phải thu</th>
              <th>Thu tiền</th>
              <th style="text-align: right;">Đã nộp</th>
              <th style="text-align: right;">Còn nợ</th>
              <th style="text-align: center;">Thao tác</th>
            </tr>
          </thead>
          <tbody>
            ${items.map((it, idx) => {
              const mReceipts = receipts.filter((r) => r.memberName === it.unitName);
              const paid = mReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
              const remaining = Math.max(0, it.expectedAmount - paid);
              const lastReceipt = mReceipts[mReceipts.length - 1] || null;

              let payBadge = '<span class="fin-badge fin-badge-danger">Chưa nộp</span>';
              if (it.expectedAmount <= 0 && paid <= 0) {
                payBadge = '<span class="fin-badge fin-badge-muted">Chưa có số liệu</span>';
              } else if (paid >= it.expectedAmount && it.expectedAmount > 0) {
                payBadge = '<span class="fin-badge fin-badge-success">Đã nộp</span>';
              } else if (paid > 0) {
                payBadge = '<span class="fin-badge fin-badge-warning">Nộp thiếu</span>';
              }

              const vLower = String(it.voucherStatus || '').toLowerCase();
              const vBadge = vLower.includes('đã ký xác nhận')
                ? '<span class="fin-badge fin-badge-success">Đã ký</span>'
                : vLower.includes('đủ số liệu')
                  ? '<span class="fin-badge fin-badge-info">Đủ SL - Chưa ký</span>'
                  : '<span class="fin-badge fin-badge-warning">Thiếu SL/ký</span>';

              const dateRange = it.fromDate || it.toDate ? `${this.formatDateVN(it.fromDate)} → ${this.formatDateVN(it.toDate)}` : '';

              const hasNote = Boolean(it.note && String(it.note).trim());
              const isUnitSelected = Boolean(this.selectedCampaignUnitName && this.selectedCampaignUnitName === it.unitName);

              return `
                <tr class="cmp-unit-row ${hasNote ? 'has-cmp-note' : ''}" data-unit-name="${this.escapeHtml(it.unitName)}" ${hasNote ? `data-cmp-note="${this.escapeHtml(it.note)}"` : ''} style="${isUnitSelected ? 'background-color: rgba(59, 130, 246, 0.14); outline: 1.5px solid var(--primary); outline-offset: -1px;' : ''}">
                  <td style="text-align: center; color: var(--text-muted);">${idx + 1}</td>
                  <td>
                    <strong>${this.escapeHtml(it.unitName)}</strong>${hasNote ? '<i class="fa-regular fa-comment-dots" style="color: var(--primary); font-size: 0.72rem; margin-left: 5px;" title="Di chuột vào dòng để xem ghi chú"></i>' : ''}
                    ${dateRange ? `<div style="font-size: 0.7rem; color: var(--text-muted);">${dateRange}</div>` : ''}
                  </td>
                  <td style="text-align: right; font-weight: 700; white-space: nowrap;">${it.expectedAmount > 0 ? this.formatMoney(it.expectedAmount) : '—'}</td>
                  <td>${payBadge}</td>
                  <td style="text-align: right; font-weight: 700; color: var(--success); white-space: nowrap;">${this.formatMoney(paid)}</td>
                  <td style="text-align: right; font-weight: 700; color: ${remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; white-space: nowrap;">${this.formatMoney(remaining)}</td>
                  <td style="text-align: center; white-space: nowrap;">
                    <button type="button" class="button button-outline button-sm btn-edit-cmp-item" data-member="${this.escapeHtml(it.unitName)}" style="padding: 2px 6px;" title="Cập nhật đơn giá, số tháng, đại diện ký">
                      <i class="fa-solid fa-pen"></i>
                    </button>
                    ${(remaining > 0 || it.expectedAmount === 0) ? `
                      <button type="button" class="button button-primary button-sm btn-record-receipt" data-member="${this.escapeHtml(it.unitName)}" data-remaining="${remaining}">
                        <i class="fa-solid fa-hand-holding-dollar"></i> Thu
                      </button>
                    ` : ''}
                    ${lastReceipt ? `
                      <button type="button" class="button button-outline button-sm btn-print-receipt" data-receipt-id="${lastReceipt.id}" style="color: var(--primary); border-color: var(--primary);" title="Xem & Xuất Phiếu Thu">
                        <i class="fa-solid fa-print"></i> Phiếu Thu
                      </button>
                      <button type="button" class="button button-outline button-sm btn-undo-receipt" data-receipt-id="${lastReceipt.id}" style="color: var(--danger); border-color: #fecaca; padding: 2px 7px;" title="Hoàn lại / Hủy ghi nhận phiếu thu này">
                        <i class="fa-solid fa-rotate-left"></i>
                      </button>
                    ` : ''}
                  </td>
                </tr>
              `;
            }).join('')}
          </tbody>
        </table>
      </div>

      ${(() => {
        const cmpExpenses = (this.fundData.fund_ledger || [])
          .filter((tx) => tx.type === 'Chi' && tx.campaignId === campaign.id)
          .sort((a, b) => String(b.date || '').localeCompare(String(a.date || '')));
        return `
          <div style="margin-top: 12px; border: 1px solid var(--border-color); border-radius: 10px; overflow: hidden;">
            <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; padding: 8px 12px; background: #fff7ed; border-bottom: 1px solid #fed7aa;">
              <div style="font-size: 0.82rem; font-weight: 700; color: #9a3412;">
                <i class="fa-solid fa-file-invoice-dollar"></i> Các phiếu Chi thuộc đợt này (${cmpExpenses.length} phiếu • Tổng: <span style="color: #c2410c;">${this.formatMoney(totalSpent)}</span>)
              </div>
              <button type="button" id="btn-cmp-manage-expenses" class="button button-outline button-sm" style="color: #c2410c; border-color: #fdba74; background: #fff; font-size: 0.74rem; padding: 3px 9px;">
                <i class="fa-solid fa-link"></i> Gắn / Chọn phiếu chi
              </button>
            </div>
            ${cmpExpenses.length === 0 ? `
              <div style="padding: 12px; text-align: center; font-size: 0.78rem; color: var(--text-muted);">
                Chưa có phiếu chi nào gắn với đợt này. Bấm <strong>Gắn / Chọn phiếu chi</strong> để liên kết các khoản chi từ Sổ Nhật ký.
              </div>
            ` : `
              <div style="max-height: 200px; overflow: auto;">
                <table class="finance-table" style="font-size: 0.78rem;">
                  <thead style="position: sticky; top: 0; background: var(--bg-card-subtle); z-index: 2;">
                    <tr>
                      <th style="width: 38px; text-align: center;">STT</th>
                      <th style="width: 86px;">Ngày</th>
                      <th style="width: 84px;">Số CT</th>
                      <th>Danh mục / Nội dung</th>
                      <th>Đối tượng</th>
                      <th style="text-align: right;">Số chi</th>
                      <th style="width: 54px; text-align: center;">Sửa</th>
                    </tr>
                  </thead>
                  <tbody>
                    ${cmpExpenses.map((tx, eIdx) => `
                      <tr>
                        <td style="text-align: center; color: var(--text-muted);">${eIdx + 1}</td>
                        <td style="white-space: nowrap;">${this.formatDateVN(tx.date)}</td>
                        <td style="font-weight: 700; white-space: nowrap;">${this.escapeHtml(tx.voucherNo || '')}</td>
                        <td>
                          <strong>${this.escapeHtml(tx.content || tx.category || '')}</strong>
                          ${tx.category && tx.content ? `<div style="font-size: 0.7rem; color: var(--text-muted);">${this.escapeHtml(tx.category)}</div>` : ''}
                        </td>
                        <td>${this.escapeHtml(tx.party || '—')}</td>
                        <td style="text-align: right; font-weight: 700; color: var(--danger); white-space: nowrap;">-${this.formatMoney(tx.amount)}</td>
                        <td style="text-align: center;">
                          <button type="button" class="button button-outline button-sm btn-cmp-edit-expense" data-tx-id="${this.escapeHtml(tx.id)}" style="padding: 2px 6px;" title="Sửa phiếu chi này">
                            <i class="fa-solid fa-pen"></i>
                          </button>
                        </td>
                      </tr>
                    `).join('')}
                  </tbody>
                </table>
              </div>
            `}
          </div>
        `;
      })()}
    `;
  }

  getFilteredFundLedgerRows(ledgerStats) {
    const sortedAsc = [...(this.fundData.fund_ledger || [])].sort((a, b) => String(a.date || '').localeCompare(String(b.date || '')));
    let runBal = ledgerStats.opening;
    const withRunning = sortedAsc.map((tx) => {
      const amt = Number(tx.amount) || 0;
      if (tx.type === 'Thu') runBal += amt;
      else if (tx.type === 'Chi') runBal -= amt;
      return { ...tx, runningBalance: runBal };
    });

    const f = this.fundLedgerFilter || {};
    const qNorm = this.removeAccents(f.search || '');
    const filteredDesc = withRunning
      .filter((tx) => {
        if (f.type && f.type !== 'all' && tx.type !== f.type) return false;
        if (f.accountId && f.accountId !== 'all' && tx.accountId !== f.accountId && tx.toAccountId !== f.accountId) return false;
        if (f.category && f.category !== 'all' && tx.category !== f.category) return false;
        if (f.fromDate && String(tx.date || '') < f.fromDate) return false;
        if (f.toDate && String(tx.date || '') > f.toDate) return false;
        if (qNorm) {
          const hay = this.removeAccents(`${tx.voucherNo || ''} ${tx.category || ''} ${tx.content || ''} ${tx.party || ''} ${tx.note || ''}`);
          if (!hay.includes(qNorm)) return false;
        }
        return true;
      })
      .reverse();

    let sumThu = 0;
    let sumChi = 0;
    filteredDesc.forEach((tx) => {
      const amt = Number(tx.amount) || 0;
      if (tx.type === 'Thu') sumThu += amt;
      else if (tx.type === 'Chi') sumChi += amt;
    });
    return { filtered: filteredDesc, sumThu, sumChi };
  }

  renderFundLedgerArea(bodyEl, ledgerStats, tabContainer) {
    const accounts = ledgerStats.accounts || [];
    const accMap = new Map(accounts.map((a) => [a.id, a]));
    const fType = this.fundLedgerFormType || 'Chi';
    const catList = fType === 'Thu' ? FUND_INCOME_CATEGORIES : fType === 'Chi' ? FUND_EXPENSE_CATEGORIES : FUND_TRANSFER_CATEGORIES;
    const ledgerCats = (this.fundData.fund_ledger || []).map((t) => String(t.category || '').trim()).filter(Boolean);
    const allCats = Array.from(new Set([...FUND_INCOME_CATEGORIES, ...FUND_EXPENSE_CATEGORIES, ...FUND_TRANSFER_CATEGORIES, ...ledgerCats]));

    const { filtered, sumThu, sumChi } = this.getFilteredFundLedgerRows(ledgerStats);
    const hasActiveFilter =
      this.fundLedgerFilter.type !== 'all' ||
      this.fundLedgerFilter.accountId !== 'all' ||
      this.fundLedgerFilter.category !== 'all' ||
      Boolean(this.fundLedgerFilter.fromDate) ||
      Boolean(this.fundLedgerFilter.toDate) ||
      Boolean(this.fundLedgerFilter.search);

    bodyEl.innerHTML = `
      <div class="finance-split-grid">
        <!-- Form nhập Nhật ký Thu / Chi / Chuyển quỹ -->
        <div class="finance-card">
          <div class="finance-card-header">
            <h3 class="finance-card-title"><i class="fa-solid fa-pen-nib" style="color: var(--primary);"></i> Lập Phiếu Thu / Chi / Chuyển quỹ</h3>
          </div>
          <form id="form-fund-ledger">
            <div class="finance-form-grid">
              <div class="finance-form-group full">
                <label>Loại giao dịch</label>
                <div class="finance-type-switch">
                  <button type="button" class="finance-type-btn ${fType === 'Chi' ? 'active' : ''}" data-type="expense" data-fl-type="Chi">Chi quỹ</button>
                  <button type="button" class="finance-type-btn ${fType === 'Thu' ? 'active' : ''}" data-type="income" data-fl-type="Thu">Thu quỹ</button>
                  <button type="button" class="finance-type-btn ${fType === 'Chuyển quỹ' ? 'active' : ''}" data-type="transfer" data-fl-type="Chuyển quỹ">Chuyển quỹ</button>
                </div>
              </div>
              <div class="finance-form-group">
                <label>Ngày giao dịch *</label>
                <input type="date" id="fl-date" class="form-control" value="${todayIso()}" required>
              </div>
              <div class="finance-form-group">
                <label>Số tiền (VNĐ) *</label>
                <input type="text" id="fl-amount" class="form-control" placeholder="1.000.000" required style="font-weight: 700;">
              </div>
              <div class="finance-form-group">
                <label>Tài khoản / Quỹ nguồn</label>
                <select id="fl-account" class="form-control">
                  ${accounts.map((a) => `<option value="${a.id}">${this.escapeHtml(a.name)}</option>`).join('')}
                </select>
              </div>
              <div class="finance-form-group">
                <label>Danh mục chuẩn</label>
                <select id="fl-cat" class="form-control">
                  ${catList.map((c) => `<option value="${this.escapeHtml(c)}">${this.escapeHtml(c)}</option>`).join('')}
                  <option value="__CUSTOM__">+ Nhập danh mục mới...</option>
                </select>
              </div>
              ${fType === 'Chuyển quỹ' ? `
                <div class="finance-form-group full">
                  <label>Tài khoản nhận</label>
                  <select id="fl-to-account" class="form-control">
                    ${accounts.map((a, idx) => `<option value="${a.id}" ${idx === 1 ? 'selected' : ''}>${this.escapeHtml(a.name)}</option>`).join('')}
                  </select>
                </div>
              ` : `
                <div class="finance-form-group full">
                  <label>Thuộc Đợt thu quỹ / Nhóm quỹ</label>
                  <select id="fl-campaign" class="form-control">
                    <option value="">— Quỹ chung (Không gắn đợt riêng) —</option>
                    ${(this.fundData.fund_campaigns || []).map((c) => `<option value="${this.escapeHtml(c.id)}">${this.escapeHtml(c.name)}</option>`).join('')}
                  </select>
                </div>
              `}
              <div class="finance-form-group full">
                <label>Nội dung diễn giải *</label>
                <input type="text" id="fl-content" class="form-control" placeholder="VD: TRP, mua ghế nhựa, nộp quỹ..." required>
              </div>
              <div class="finance-form-group">
                <label>Đối tượng / Người nhận</label>
                <input type="text" id="fl-party" class="form-control" placeholder="VD: Quỹ, anh Thảo, Mua hàng...">
              </div>
              <div class="finance-form-group">
                <label>Ghi chú</label>
                <input type="text" id="fl-note" class="form-control" placeholder="Số chứng từ...">
              </div>
              <div class="finance-form-group full">
                <label>Tài liệu / Hình ảnh chứng từ đi kèm (lưu lên Drive)</label>
                <input type="file" id="fl-attachments" class="form-control" accept="image/*,.pdf" multiple style="padding: 5px 8px; height: auto; font-size: 0.78rem;">
                <div id="fl-att-preview-names" style="font-size: 0.73rem; color: var(--text-muted); margin-top: 3px;"></div>
              </div>
              <div class="finance-form-group full" style="margin-top: 4px;">
                <button type="submit" id="btn-fl-submit" class="button button-primary" style="width: 100%; justify-content: center; font-weight: 700;">
                  <i class="fa-solid fa-check"></i> Ghi vào Sổ Nhật ký
                </button>
              </div>
            </div>
          </form>
        </div>

        <!-- Bảng Sổ Nhật ký Thu - Chi -->
        <div class="finance-card">
          <div class="finance-card-header" style="flex-wrap: wrap; gap: 8px;">
            <h3 class="finance-card-title"><i class="fa-solid fa-list-check" style="color: var(--success);"></i> Sổ Nhật ký Thu – Chi & Lũy kế (${filtered.length})</h3>
            <div style="display: flex; gap: 6px; align-items: center; flex-wrap: wrap;">
              <button type="button" id="btn-expand-fund-ledger" class="button button-outline button-sm" title="Phóng to Sổ Nhật ký để xem đầy đủ & sửa nhanh">
                <i class="fa-solid fa-up-right-and-down-left-from-center"></i> Phóng to
              </button>
              <button type="button" id="btn-export-filtered-report" class="button button-outline button-sm" style="color: #059669; border-color: #6ee7b7;" title="Xuất bảng kê báo cáo Thu - Chi theo bộ lọc hiện tại (mẫu Xuat_BaoCao)">
                <i class="fa-solid fa-file-export"></i> Xuất báo cáo lọc (.xlsx)
              </button>
              <input type="file" id="fin-import-ledger-input" accept=".xlsx,.xls,.csv" style="display: none;">
              <button type="button" id="btn-import-ledger-excel" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc;">
                <i class="fa-solid fa-file-import"></i> Nhập Excel
              </button>
            </div>
          </div>

          <div style="display: flex; flex-wrap: wrap; gap: 6px; align-items: center; margin-bottom: 8px;">
            <select id="fl-filter-type" class="form-control" style="width: 106px; flex: 0 0 106px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.fundLedgerFilter.type === 'all' ? 'selected' : ''}>Tất cả loại</option>
              <option value="Thu" ${this.fundLedgerFilter.type === 'Thu' ? 'selected' : ''}>Thu</option>
              <option value="Chi" ${this.fundLedgerFilter.type === 'Chi' ? 'selected' : ''}>Chi</option>
              <option value="Chuyển quỹ" ${this.fundLedgerFilter.type === 'Chuyển quỹ' ? 'selected' : ''}>Chuyển quỹ</option>
            </select>
            <select id="fl-filter-acc" class="form-control" style="width: 128px; flex: 0 0 128px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.fundLedgerFilter.accountId === 'all' ? 'selected' : ''}>Tất cả Quỹ/TK</option>
              ${accounts.map((a) => `<option value="${a.id}" ${this.fundLedgerFilter.accountId === a.id ? 'selected' : ''}>${this.escapeHtml(a.name)}</option>`).join('')}
            </select>
            <select id="fl-filter-cat" class="form-control" style="width: 162px; flex: 0 1 162px; height: 32px; padding: 4px 8px; font-size: 0.77rem;">
              <option value="all" ${this.fundLedgerFilter.category === 'all' ? 'selected' : ''}>Tất cả danh mục</option>
              ${allCats.map((c) => `<option value="${this.escapeHtml(c)}" ${this.fundLedgerFilter.category === c ? 'selected' : ''}>${this.escapeHtml(c)}</option>`).join('')}
            </select>
            <input type="date" id="fl-filter-from" class="form-control" value="${this.escapeHtml(this.fundLedgerFilter.fromDate || '')}" title="Từ ngày" style="width: 126px; flex: 0 0 126px; height: 32px; padding: 4px 6px; font-size: 0.77rem;">
            <input type="date" id="fl-filter-to" class="form-control" value="${this.escapeHtml(this.fundLedgerFilter.toDate || '')}" title="Đến ngày" style="width: 126px; flex: 0 0 126px; height: 32px; padding: 4px 6px; font-size: 0.77rem;">
            <input type="text" id="fl-filter-search" class="form-control" placeholder="Tìm không dấu: pccc, anh thao..." value="${this.escapeHtml(this.fundLedgerFilter.search)}" style="width: auto; flex: 1 1 165px; min-width: 140px; height: 32px; padding: 4px 10px; font-size: 0.77rem;">
            ${hasActiveFilter ? `
              <button type="button" id="btn-fl-reset" class="button button-outline button-sm" style="height: 32px; color: var(--danger); border-color: #fecaca; white-space: nowrap;" title="Xóa toàn bộ bộ lọc">
                <i class="fa-solid fa-filter-circle-xmark"></i> Xóa lọc
              </button>
            ` : ''}
          </div>

          <div style="display: flex; gap: 14px; flex-wrap: wrap; align-items: center; padding: 7px 11px; margin-bottom: 10px; border-radius: 8px; background: var(--bg-card-subtle); font-size: 0.77rem;">
            <span>Khớp: <strong>${filtered.length}</strong> giao dịch</span>
            <span style="color: var(--success);">Tổng Thu: <strong>+${this.formatMoney(sumThu)}</strong></span>
            <span style="color: var(--danger);">Tổng Chi: <strong>-${this.formatMoney(sumChi)}</strong></span>
            <span style="color: var(--primary);">Chênh lệch: <strong>${this.formatMoney(sumThu - sumChi)}</strong></span>
          </div>

          <div class="finance-table-wrap" style="max-height: calc(100vh - 410px); min-height: 280px; overflow: auto;">
            <table class="finance-table">
              <thead style="position: sticky; top: 0; z-index: 2; background: var(--bg-card-subtle);">
                <tr>
                  <th>Ngày</th>
                  <th>Loại</th>
                  <th>Quỹ / TK</th>
                  <th>Danh mục</th>
                  <th>Nội dung / Đối tượng</th>
                  <th style="text-align: right;">Số tiền</th>
                  <th style="text-align: right;">Tồn lũy kế</th>
                  <th style="text-align: center; width: 104px;">Thao tác</th>
                </tr>
              </thead>
              <tbody>
                ${filtered.length === 0 ? `
                  <tr><td colspan="8" style="text-align: center; padding: 24px; color: var(--text-muted);">Không có giao dịch nào khớp bộ lọc.</td></tr>
                ` : filtered.map((tx) => {
                  const accName = accMap.get(tx.accountId)?.name || tx.accountId;
                  const toAccName = tx.toAccountId ? (accMap.get(tx.toAccountId)?.name || tx.toAccountId) : '';
                  const badge = tx.type === 'Thu'
                    ? '<span class="fin-badge fin-badge-success">Thu</span>'
                    : tx.type === 'Chi'
                      ? '<span class="fin-badge fin-badge-danger">Chi</span>'
                      : '<span class="fin-badge fin-badge-info">Chuyển</span>';
                  const amtColor = tx.type === 'Thu' ? 'var(--success)' : tx.type === 'Chi' ? 'var(--danger)' : 'var(--primary)';
                  const sign = tx.type === 'Thu' ? '+' : tx.type === 'Chi' ? '-' : '⇄ ';
                  const attCount = Array.isArray(tx.attachments) ? tx.attachments.length : 0;
                  const isRowSelected = tx.id === this.selectedLedgerTxId;
                  return `
                    <tr class="fl-ledger-row" data-id="${tx.id}" style="cursor: pointer; ${isRowSelected ? 'background: var(--primary-subtle);' : ''}" title="Click để xem ảnh chứng từ • Nhấp đúp để xem chi tiết & sửa/xóa">
                      <td style="white-space: nowrap;">${this.formatDateVN(tx.date)}</td>
                      <td style="text-align: center;">${badge}</td>
                      <td style="white-space: nowrap; font-size: 0.76rem;">${this.escapeHtml(toAccName ? `${accName} → ${toAccName}` : accName)}</td>
                      <td style="font-size: 0.76rem; max-width: 135px; white-space: normal; word-break: break-word;"><strong>${this.escapeHtml(tx.category)}</strong></td>
                      <td style="max-width: 210px; white-space: normal; word-break: break-word;">
                        <strong>${this.escapeHtml(tx.content)}</strong>
                        ${tx.party ? `<span style="color: var(--text-muted); font-size: 0.74rem;"> • ${this.escapeHtml(tx.party)}</span>` : ''}
                        ${attCount > 0 ? `<span class="fin-badge fin-badge-info" style="margin-left: 4px; font-size: 0.68rem;" title="Có ${attCount} tài liệu/hình ảnh đính kèm"><i class="fa-solid fa-paperclip"></i> ${attCount}</span>` : ''}
                      </td>
                      <td style="text-align: right; font-weight: 700; color: ${amtColor}; white-space: nowrap;">${sign}${this.formatMoney(tx.amount)}</td>
                      <td style="text-align: right; font-weight: 700; white-space: nowrap;">${this.formatMoney(tx.runningBalance)}</td>
                      <td style="text-align: center; white-space: nowrap;">
                        ${tx.type === 'Thu' ? `<button type="button" class="button button-outline button-sm btn-print-fl-rec" data-id="${tx.id}" style="padding: 2px 6px; color: #0284c7; border-color: transparent;" title="In Phiếu Thu"><i class="fa-solid fa-print"></i></button>` : ''}
                        <button type="button" class="button button-outline button-sm btn-edit-fl" data-id="${tx.id}" style="padding: 2px 6px; color: var(--primary); border-color: transparent;" title="Sửa giao dịch"><i class="fa-solid fa-pen"></i></button>
                        <button type="button" class="button button-outline button-sm btn-del-fl" data-id="${tx.id}" style="padding: 2px 6px; color: var(--danger); border-color: transparent;" title="Xóa giao dịch"><i class="fa-solid fa-trash"></i></button>
                      </td>
                    </tr>
                  `;
                }).join('')}
              </tbody>
            </table>
          </div>

          <div id="fl-selected-attachment-panel" style="margin-top: 12px;"></div>
        </div>
      </div>
    `;

    this.bindMoneyInput(bodyEl.querySelector('#fl-amount'));
    this.bindTransferAccountSwap(bodyEl.querySelector('#fl-account'), bodyEl.querySelector('#fl-to-account'));
    bodyEl.querySelector('#fl-cat')?.addEventListener('change', (e) => {
      if (e.target.value !== '__CUSTOM__') return;
      const custom = prompt('Nhập tên danh mục mới:');
      if (custom && custom.trim()) {
        const val = custom.trim();
        const opt = document.createElement('option');
        opt.value = val;
        opt.textContent = val;
        e.target.insertBefore(opt, e.target.lastElementChild);
        e.target.value = val;
      } else {
        e.target.selectedIndex = 0;
      }
    });
    bodyEl.querySelectorAll('[data-fl-type]').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.fundLedgerFormType = btn.getAttribute('data-fl-type') || 'Chi';
        this.renderFundTab(tabContainer);
      });
    });

    const flAttInput = bodyEl.querySelector('#fl-attachments');
    const flAttPreviewNames = bodyEl.querySelector('#fl-att-preview-names');
    flAttInput?.addEventListener('change', () => {
      const files = Array.from(flAttInput.files || []);
      if (flAttPreviewNames) {
        flAttPreviewNames.textContent = files.length > 0 ? `Đã chọn ${files.length} tệp: ${files.map((f) => f.name).join(', ')}` : '';
      }
    });

    bodyEl.querySelector('#form-fund-ledger')?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const date = bodyEl.querySelector('#fl-date')?.value || todayIso();
      const amount = this.parseFormattedNumber(bodyEl.querySelector('#fl-amount')?.value);
      const accountId = bodyEl.querySelector('#fl-account')?.value || accounts[0]?.id || 'TK-QUY-01';
      const toAccountId = bodyEl.querySelector('#fl-to-account')?.value || '';
      const campaignId = fType === 'Chuyển quỹ' ? '' : (bodyEl.querySelector('#fl-campaign')?.value || '');
      const category = bodyEl.querySelector('#fl-cat')?.value || 'Chi khác / Tạm ứng';
      const content = bodyEl.querySelector('#fl-content')?.value?.trim() || '';
      const party = bodyEl.querySelector('#fl-party')?.value?.trim() || '';
      const note = bodyEl.querySelector('#fl-note')?.value?.trim() || '';
      const files = Array.from(flAttInput?.files || []);

      if (amount <= 0 || !content) {
        this.showToast('Vui lòng nhập đầy đủ Số tiền và Nội dung.', 'error');
        return;
      }
      if (fType === 'Chuyển quỹ' && accountId === toAccountId) {
        this.showToast('Tài khoản chuyển và nhận không được trùng nhau.', 'error');
        return;
      }

      const prefix = fType === 'Thu' ? 'PT' : fType === 'Chi' ? 'PC' : 'CK';
      const voucherNo = `${prefix}-${String((this.fundData.fund_ledger || []).length + 1).padStart(3, '0')}`;
      const newTxId = `FL-${Date.now()}`;
      let attachments = [];

      if (files.length > 0) {
        const submitBtn = bodyEl.querySelector('#btn-fl-submit');
        if (submitBtn) {
          submitBtn.disabled = true;
          submitBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải chứng từ lên Drive...';
        }
        try {
          attachments = await this.uploadLedgerAttachmentsToDrive(files, { voucherNo, date });
        } catch (err) {
          this.showToast(`Lỗi tải ảnh chứng từ lên Drive: ${err.message || err}`, 'error');
          if (submitBtn) {
            submitBtn.disabled = false;
            submitBtn.innerHTML = '<i class="fa-solid fa-check"></i> Ghi vào Sổ Nhật ký';
          }
          return;
        }
      }

      this.fundData.fund_ledger.push({
        id: newTxId,
        voucherNo,
        date,
        type: fType,
        accountId,
        toAccountId: fType === 'Chuyển quỹ' ? toAccountId : '',
        campaignId,
        category,
        amount,
        content,
        party,
        note,
        attachments,
      });
      this.selectedLedgerTxId = newTxId;
      this.saveFundLocal();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã ghi nhận ${voucherNo} vào Sổ Nhật ký!`, 'success');
    });

    bodyEl.querySelector('#btn-export-filtered-report')?.addEventListener('click', () => {
      this.exportFilteredFundReportExcel(ledgerStats);
    });
    bodyEl.querySelector('#fl-filter-type')?.addEventListener('change', (e) => {
      this.fundLedgerFilter.type = e.target.value;
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#fl-filter-acc')?.addEventListener('change', (e) => {
      this.fundLedgerFilter.accountId = e.target.value;
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#fl-filter-cat')?.addEventListener('change', (e) => {
      this.fundLedgerFilter.category = e.target.value;
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#fl-filter-from')?.addEventListener('change', (e) => {
      this.fundLedgerFilter.fromDate = e.target.value || '';
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#fl-filter-to')?.addEventListener('change', (e) => {
      this.fundLedgerFilter.toDate = e.target.value || '';
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#btn-fl-reset')?.addEventListener('click', () => {
      this.fundLedgerFilter = { type: 'all', accountId: 'all', category: 'all', fromDate: '', toDate: '', search: '' };
      this.renderFundTab(tabContainer);
    });
    bodyEl.querySelector('#fl-filter-search')?.addEventListener('input', (e) => {
      const pos = e.target.selectionStart || 0;
      this.fundLedgerFilter.search = e.target.value || '';
      this.renderFundTab(tabContainer);
      const nextInput = tabContainer.querySelector('#fl-filter-search');
      if (nextInput) {
        nextInput.focus();
        try { nextInput.setSelectionRange(pos, pos); } catch (_) {}
      }
    });
    const previewPanel = bodyEl.querySelector('#fl-selected-attachment-panel');
    const selectedTx = filtered.find((t) => t.id === this.selectedLedgerTxId) || null;
    if (previewPanel) {
      this.renderLedgerSelectedPreview(previewPanel, selectedTx, accMap, tabContainer);
    }

    bodyEl.querySelectorAll('.fl-ledger-row').forEach((row) => {
      row.addEventListener('click', (e) => {
        if (e.target.closest('button')) return;
        const id = row.getAttribute('data-id') || '';
        this.selectedLedgerTxId = id;
        bodyEl.querySelectorAll('.fl-ledger-row').forEach((r) => {
          r.style.background = r.getAttribute('data-id') === id ? 'var(--primary-subtle)' : '';
        });
        const tx = filtered.find((t) => t.id === id) || null;
        if (previewPanel) this.renderLedgerSelectedPreview(previewPanel, tx, accMap, tabContainer);
      });
      row.addEventListener('dblclick', (e) => {
        if (e.target.closest('button')) return;
        const id = row.getAttribute('data-id') || '';
        if (id) this.openFundLedgerDetailModal(id, tabContainer);
      });
    });

    bodyEl.querySelectorAll('.btn-print-fl-rec').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        const tx = (this.fundData.fund_ledger || []).find((t) => t.id === id);
        if (tx) this.openLedgerReceiptModal(tx, accMap, tabContainer);
      });
    });
    bodyEl.querySelectorAll('.btn-edit-fl').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        if (id) this.openEditFundLedgerModal(id, tabContainer);
      });
    });
    bodyEl.querySelectorAll('.btn-del-fl').forEach((btn) => {
      btn.addEventListener('click', () => {
        const id = btn.getAttribute('data-id');
        this.deleteFundLedgerTx(id, tabContainer);
      });
    });

    const ledgerFileInput = bodyEl.querySelector('#fin-import-ledger-input');
    bodyEl.querySelector('#btn-import-ledger-excel')?.addEventListener('click', () => ledgerFileInput?.click());
    ledgerFileInput?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (f) await this.importFundLedgerFromExcel(f, tabContainer);
    });

    bodyEl.querySelector('#btn-expand-fund-ledger')?.addEventListener('click', () => {
      this.openExpandedFundLedgerModal(ledgerStats, tabContainer);
    });

    if (document.getElementById('finance-expanded-ledger-modal')) {
      this.openExpandedFundLedgerModal(ledgerStats, tabContainer);
    }
  }

  openExpandedFundLedgerModal(ledgerStats, tabContainer) {
    document.getElementById('finance-expanded-ledger-modal')?.remove();
    const accounts = ledgerStats?.accounts || this.fundData.fund_accounts || [];
    const accMap = new Map(accounts.map((a) => [a.id, a]));
    const { filtered, sumThu, sumChi } = this.getFilteredFundLedgerRows(ledgerStats);

    const modal = document.createElement('div');
    modal.id = 'finance-expanded-ledger-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed; inset:0; z-index:1200; background:rgba(15,23,42,0.62); display:flex; align-items:center; justify-content:center; padding:12px;';
    modal.innerHTML = `
      <style>
        #finance-expanded-ledger-modal .exp-ledger-table th,
        #finance-expanded-ledger-modal .exp-ledger-table td {
          padding: 4px 8px;
          font-size: 0.78rem;
          line-height: 1.25;
        }
        #finance-expanded-ledger-modal .exp-ledger-table tbody tr:hover {
          background: rgba(2, 132, 199, 0.05);
        }
      </style>
      <div class="card" style="width:97vw; max-width:1460px; max-height:94vh; display:flex; flex-direction:column; padding:14px 18px; overflow:hidden;">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; padding-bottom:10px; border-bottom:1px solid var(--border); flex-wrap:wrap;">
          <div>
            <h3 style="margin:0; font-size:1.02rem; font-weight:700; color:var(--text-main);">
              <i class="fa-solid fa-list-check" style="color:var(--success); margin-right:6px;"></i>
              Sổ Nhật ký Thu – Chi & Lũy kế (${filtered.length} giao dịch)
            </h3>
            <div style="font-size:0.76rem; color:var(--text-muted); margin-top:2px;">
              Nhấp đúp dòng để sửa nhanh trực tiếp • Hoặc bấm <i class="fa-solid fa-pen"></i> để sửa chi tiết &amp; chứng từ đính kèm
            </div>
          </div>
          <div style="display:flex; gap:6px; align-items:center;">
            <button type="button" id="btn-exp-fl-export" class="button button-outline button-sm" style="color:#059669; border-color:#6ee7b7;">
              <i class="fa-solid fa-file-export"></i> Xuất báo cáo lọc (.xlsx)
            </button>
            <button type="button" id="btn-close-exp-fl" class="button button-outline button-sm">
              <i class="fa-solid fa-xmark"></i> Đóng
            </button>
          </div>
        </div>

        <div style="display:flex; gap:16px; flex-wrap:wrap; align-items:center; padding:7px 12px; margin:8px 0; border-radius:8px; background:var(--bg-card-subtle); font-size:0.8rem;">
          <span>Khớp: <strong>${filtered.length}</strong> giao dịch</span>
          <span style="color:var(--success);">Tổng Thu: <strong>+${this.formatMoney(sumThu)}</strong></span>
          <span style="color:var(--danger);">Tổng Chi: <strong>-${this.formatMoney(sumChi)}</strong></span>
          <span style="color:var(--primary);">Chênh lệch: <strong>${this.formatMoney(sumThu - sumChi)}</strong></span>
        </div>

        <div class="finance-table-wrap" style="flex:1; overflow:auto; border:1px solid var(--border); border-radius:8px;">
          <table class="finance-table exp-ledger-table" style="width:100%;">
            <thead style="position:sticky; top:0; z-index:3; background:var(--bg-card-subtle);">
              <tr>
                <th style="width:92px;">Ngày</th>
                <th style="width:68px; text-align:center;">Loại</th>
                <th>Quỹ / TK</th>
                <th>Danh mục</th>
                <th>Nội dung diễn giải</th>
                <th>Đối tượng</th>
                <th>Ghi chú</th>
                <th style="text-align:right;">Số tiền</th>
                <th style="text-align:right;">Tồn lũy kế</th>
                <th style="text-align:center; width:108px;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${filtered.length === 0 ? `
                <tr><td colspan="10" style="text-align:center; padding:24px; color:var(--text-muted);">Không có giao dịch nào khớp bộ lọc.</td></tr>
              ` : filtered.map((tx) => {
                const accName = accMap.get(tx.accountId)?.name || tx.accountId;
                const toAccName = tx.toAccountId ? (accMap.get(tx.toAccountId)?.name || tx.toAccountId) : '';
                const badge = tx.type === 'Thu'
                  ? '<span class="fin-badge fin-badge-success" style="padding:1px 6px; font-size:0.71rem;">Thu</span>'
                  : tx.type === 'Chi'
                    ? '<span class="fin-badge fin-badge-danger" style="padding:1px 6px; font-size:0.71rem;">Chi</span>'
                    : '<span class="fin-badge fin-badge-info" style="padding:1px 6px; font-size:0.71rem;">Chuyển</span>';
                const amtColor = tx.type === 'Thu' ? 'var(--success)' : tx.type === 'Chi' ? 'var(--danger)' : 'var(--primary)';
                const sign = tx.type === 'Thu' ? '+' : tx.type === 'Chi' ? '-' : '⇄ ';
                const attCount = Array.isArray(tx.attachments) ? tx.attachments.length : 0;
                return `
                  <tr class="exp-fl-row" data-id="${this.escapeHtml(tx.id)}" style="cursor:pointer;">
                    <td style="white-space:nowrap;">${this.formatDateVN(tx.date)}</td>
                    <td style="text-align:center;">${badge}</td>
                    <td style="white-space:nowrap;">${this.escapeHtml(toAccName ? `${accName} → ${toAccName}` : accName)}</td>
                    <td><strong>${this.escapeHtml(tx.category)}</strong></td>
                    <td>
                      <strong>${this.escapeHtml(tx.content)}</strong>
                      ${attCount > 0 ? `<span class="fin-badge fin-badge-info" style="margin-left:4px; font-size:0.68rem;" title="Có ${attCount} tệp đính kèm"><i class="fa-solid fa-paperclip"></i> ${attCount}</span>` : ''}
                    </td>
                    <td style="color:var(--text-muted);">${this.escapeHtml(tx.party || '—')}</td>
                    <td style="color:var(--text-muted);">${this.escapeHtml(tx.note || '')}</td>
                    <td style="text-align:right; font-weight:700; color:${amtColor}; white-space:nowrap;">${sign}${this.formatMoney(tx.amount)}</td>
                    <td style="text-align:right; font-weight:700; white-space:nowrap;">${this.formatMoney(tx.runningBalance)}</td>
                    <td style="text-align:center; white-space:nowrap;">
                      ${tx.type === 'Thu' ? `<button type="button" class="button button-outline button-sm btn-exp-fl-print" data-id="${this.escapeHtml(tx.id)}" style="padding:2px 6px; color:#0284c7; border-color:transparent;" title="In Phiếu Thu"><i class="fa-solid fa-print"></i></button>` : ''}
                      <button type="button" class="button button-outline button-sm btn-exp-fl-edit" data-id="${this.escapeHtml(tx.id)}" style="padding:2px 6px; color:var(--primary); border-color:transparent;" title="Sửa chi tiết"><i class="fa-solid fa-pen"></i></button>
                      <button type="button" class="button button-outline button-sm btn-exp-fl-del" data-id="${this.escapeHtml(tx.id)}" style="padding:2px 6px; color:var(--danger); border-color:transparent;" title="Xóa giao dịch"><i class="fa-solid fa-trash"></i></button>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const close = () => {
      document.removeEventListener('keydown', onEsc);
      modal.remove();
    };
    const onEsc = (e) => {
      if (e.key === 'Escape') close();
    };
    document.addEventListener('keydown', onEsc);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) close();
    });
    modal.querySelector('#btn-close-exp-fl').onclick = close;
    modal.querySelector('#btn-exp-fl-export').onclick = () => this.exportFilteredFundReportExcel(ledgerStats);

    modal.querySelectorAll('.btn-exp-fl-print').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const id = btn.getAttribute('data-id') || '';
        const tx = (this.fundData.fund_ledger || []).find((t) => t.id === id);
        if (tx) this.openLedgerReceiptModal(tx, accMap, tabContainer);
      };
    });

    modal.querySelectorAll('.btn-exp-fl-edit').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const id = btn.getAttribute('data-id') || '';
        if (id) this.openEditFundLedgerModal(id, tabContainer);
      };
    });

    modal.querySelectorAll('.btn-exp-fl-del').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const id = btn.getAttribute('data-id') || '';
        this.deleteFundLedgerTx(id, tabContainer);
      };
    });

    modal.querySelectorAll('.exp-fl-row').forEach((tr) => {
      tr.ondblclick = () => {
        const id = tr.getAttribute('data-id') || '';
        const tx = (this.fundData.fund_ledger || []).find((t) => t.id === id);
        if (!tx || tr.dataset.editing === '1') return;
        tr.dataset.editing = '1';
        const accName = accMap.get(tx.accountId)?.name || tx.accountId;
        const toAccName = tx.toAccountId ? (accMap.get(tx.toAccountId)?.name || tx.toAccountId) : '';
        const badge = tx.type === 'Thu'
          ? '<span class="fin-badge fin-badge-success" style="padding:1px 6px; font-size:0.71rem;">Thu</span>'
          : tx.type === 'Chi'
            ? '<span class="fin-badge fin-badge-danger" style="padding:1px 6px; font-size:0.71rem;">Chi</span>'
            : '<span class="fin-badge fin-badge-info" style="padding:1px 6px; font-size:0.71rem;">Chuyển</span>';
        tr.innerHTML = `
          <td><input type="date" class="form-control exp-fl-in-date" value="${this.escapeHtml(tx.date || todayIso())}" style="padding:2px 4px; font-size:0.76rem; width:115px;"></td>
          <td style="text-align:center;">${badge}</td>
          <td style="white-space:nowrap;">${this.escapeHtml(toAccName ? `${accName} → ${toAccName}` : accName)}</td>
          <td><input type="text" class="form-control exp-fl-in-cat" value="${this.escapeHtml(tx.category || '')}" style="padding:2px 6px; font-size:0.76rem;"></td>
          <td><input type="text" class="form-control exp-fl-in-content" value="${this.escapeHtml(tx.content || '')}" style="padding:2px 6px; font-size:0.76rem; font-weight:700;"></td>
          <td><input type="text" class="form-control exp-fl-in-party" value="${this.escapeHtml(tx.party || '')}" placeholder="Đối tượng" style="padding:2px 6px; font-size:0.76rem;"></td>
          <td><input type="text" class="form-control exp-fl-in-note" value="${this.escapeHtml(tx.note || '')}" placeholder="Ghi chú" style="padding:2px 6px; font-size:0.76rem;"></td>
          <td><input type="text" class="form-control exp-fl-in-amount" value="${this.formatNumberDots(tx.amount)}" style="padding:2px 6px; font-size:0.76rem; text-align:right; font-weight:700; min-width:95px;"></td>
          <td style="text-align:right; font-weight:700; white-space:nowrap;">${this.formatMoney(tx.runningBalance)}</td>
          <td style="text-align:center; white-space:nowrap;">
            <button type="button" class="button button-primary button-sm btn-exp-fl-inline-save" style="padding:2px 7px; font-size:0.72rem;" title="Lưu (Enter)">
              <i class="fa-solid fa-check"></i> Lưu
            </button>
            <button type="button" class="button button-outline button-sm btn-exp-fl-inline-cancel" style="padding:2px 6px; font-size:0.72rem;" title="Hủy (Esc)">
              <i class="fa-solid fa-xmark"></i>
            </button>
          </td>
        `;
        const amtInp = tr.querySelector('.exp-fl-in-amount');
        this.bindMoneyInput(amtInp);
        const contentInp = tr.querySelector('.exp-fl-in-content');
        contentInp?.focus();
        contentInp?.select();

        const saveInline = () => {
          const newAmt = this.parseFormattedNumber(amtInp?.value);
          const newContent = contentInp?.value?.trim() || '';
          if (newAmt <= 0 || !newContent) {
            this.showToast('Số tiền phải > 0 và Nội dung không được để trống.', 'error');
            return;
          }
          tx.date = tr.querySelector('.exp-fl-in-date')?.value || tx.date;
          tx.category = tr.querySelector('.exp-fl-in-cat')?.value?.trim() || tx.category;
          tx.content = newContent;
          tx.party = tr.querySelector('.exp-fl-in-party')?.value?.trim() || '';
          tx.note = tr.querySelector('.exp-fl-in-note')?.value?.trim() || '';
          tx.amount = newAmt;
          this.saveFundLocal();
          if (tabContainer) this.renderFundTab(tabContainer);
          this.showToast('Đã cập nhật giao dịch!', 'success');
        };

        tr.querySelector('.btn-exp-fl-inline-save').onclick = (e) => {
          e.stopPropagation();
          saveInline();
        };
        tr.querySelector('.btn-exp-fl-inline-cancel').onclick = (e) => {
          e.stopPropagation();
          this.openExpandedFundLedgerModal(ledgerStats, tabContainer);
        };
        tr.querySelectorAll('input').forEach((inp) => {
          inp.addEventListener('keydown', (ev) => {
            if (ev.key === 'Enter') {
              ev.preventDefault();
              saveInline();
            } else if (ev.key === 'Escape') {
              ev.stopPropagation();
              this.openExpandedFundLedgerModal(ledgerStats, tabContainer);
            }
          });
        });
      };
    });
  }

  openExpandedCampaignTableModal(campaign, tabContainer) {
    document.getElementById('finance-expanded-cmp-modal')?.remove();
    const items = this.getCampaignItemsNormalized(campaign);
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);
    let totalExpected = 0;
    let totalCollected = 0;
    const rowsData = items.map((it, idx) => {
      const mReceipts = receipts.filter((r) => r.memberName === it.unitName);
      const paid = mReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
      const remaining = Math.max(0, (Number(it.expectedAmount) || 0) - paid);
      const lastReceipt = mReceipts[mReceipts.length - 1] || null;
      totalExpected += Number(it.expectedAmount) || 0;
      totalCollected += paid;
      const payerText =
        Array.from(new Set(mReceipts.map((r) => r.payerDisplayName || r.payerSigner || '').filter(Boolean))).join(', ') ||
        it.signer ||
        '—';
      const paidDateText = Array.from(
        new Set(mReceipts.map((r) => (r.paidDate ? this.formatDateVN(r.paidDate) : '')).filter(Boolean))
      ).join(', ');
      let payBadge = '<span class="fin-badge fin-badge-danger" style="padding:1px 6px; font-size:0.71rem;">Chưa nộp</span>';
      if (it.expectedAmount <= 0 && paid <= 0) {
        payBadge = '<span class="fin-badge fin-badge-muted" style="padding:1px 6px; font-size:0.71rem;">Chưa có SL</span>';
      } else if (paid >= it.expectedAmount && it.expectedAmount > 0) {
        payBadge = '<span class="fin-badge fin-badge-success" style="padding:1px 6px; font-size:0.71rem;">Đã nộp</span>';
      } else if (paid > 0) {
        payBadge = '<span class="fin-badge fin-badge-warning" style="padding:1px 6px; font-size:0.71rem;">Nộp thiếu</span>';
      }
      return { idx: idx + 1, it, paid, remaining, lastReceipt, payerText, paidDateText, payBadge };
    });
    const totalRemaining = Math.max(0, totalExpected - totalCollected);
    const pct = totalExpected > 0 ? Math.min(100, Math.round((totalCollected / totalExpected) * 100)) : 0;

    const modal = document.createElement('div');
    modal.id = 'finance-expanded-cmp-modal';
    modal.className = 'modal-overlay';
    modal.style.cssText = 'position:fixed; inset:0; z-index:1200; background:rgba(15,23,42,0.62); display:flex; align-items:center; justify-content:center; padding:12px;';
    modal.innerHTML = `
      <style>
        #finance-expanded-cmp-modal .exp-cmp-table th,
        #finance-expanded-cmp-modal .exp-cmp-table td {
          padding: 4px 8px;
          font-size: 0.78rem;
          line-height: 1.25;
        }
        #finance-expanded-cmp-modal .exp-cmp-table tbody tr:hover {
          background: rgba(2, 132, 199, 0.05);
        }
      </style>
      <div class="card" style="width:97vw; max-width:1440px; max-height:94vh; display:flex; flex-direction:column; padding:14px 18px; overflow:hidden;">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:12px; padding-bottom:10px; border-bottom:1px solid var(--border); flex-wrap:wrap;">
          <div>
            <h3 style="margin:0; font-size:1.02rem; font-weight:700; color:var(--text-main);">
              <i class="fa-solid fa-table" style="color:var(--primary); margin-right:6px;"></i>
              ${this.escapeHtml(campaign.name)}
            </h3>
            <div style="font-size:0.76rem; color:var(--text-muted); margin-top:2px;">
              Dự án: <strong>${this.escapeHtml(campaign.projectName || '—')}</strong> • Hạn hoàn thành: <strong>${this.formatDateVN(campaign.dueDate)}</strong> • Nhấp đúp dòng hoặc bấm <i class="fa-solid fa-pen"></i> để sửa
            </div>
          </div>
          <div style="display:flex; gap:6px; align-items:center;">
            <button type="button" id="btn-exp-cmp-add-unit" class="button button-primary button-sm" style="background:var(--success); border-color:var(--success);">
              <i class="fa-solid fa-plus"></i> Thêm đơn vị
            </button>
            <button type="button" id="btn-exp-cmp-excel" class="button button-outline button-sm" style="color:#0284c7; border-color:#7dd3fc;">
              <i class="fa-solid fa-file-excel"></i> Xuất Excel
            </button>
            <button type="button" id="btn-close-exp-cmp" class="button button-outline button-sm">
              <i class="fa-solid fa-xmark"></i> Đóng
            </button>
          </div>
        </div>

        <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(150px, 1fr)); gap:8px; margin:8px 0;">
          <div style="background:var(--bg-card-subtle); padding:6px 10px; border-radius:8px; font-size:0.76rem;">
            <div style="color:var(--text-muted);">Đơn vị tham gia</div>
            <strong style="font-size:0.95rem;">${items.length} đơn vị</strong>
          </div>
          <div style="background:var(--bg-card-subtle); padding:6px 10px; border-radius:8px; font-size:0.76rem;">
            <div style="color:var(--text-muted);">Tổng phải thu</div>
            <strong style="font-size:0.95rem; color:var(--primary);">${this.formatMoney(totalExpected)}</strong>
          </div>
          <div style="background:var(--success-subtle); padding:6px 10px; border-radius:8px; font-size:0.76rem;">
            <div style="color:var(--text-muted);">Đã thu thực tế (${pct}%)</div>
            <strong style="font-size:0.95rem; color:var(--success);">${this.formatMoney(totalCollected)}</strong>
          </div>
          <div style="background:var(--danger-subtle); padding:6px 10px; border-radius:8px; font-size:0.76rem;">
            <div style="color:var(--text-muted);">Còn phải thu</div>
            <strong style="font-size:0.95rem; color:var(--danger);">${this.formatMoney(totalRemaining)}</strong>
          </div>
        </div>

        <div class="finance-table-wrap" style="flex:1; overflow:auto; border:1px solid var(--border); border-radius:8px;">
          <table class="finance-table exp-cmp-table" style="width:100%;">
            <thead style="position:sticky; top:0; z-index:3; background:var(--bg-card-subtle);">
              <tr>
                <th style="width:40px; text-align:center;">STT</th>
                <th>Đơn vị / Thành viên</th>
                <th style="text-align:right;">Phải thu</th>
                <th>Đại diện / Người nộp</th>
                <th>Thu tiền</th>
                <th style="text-align:right;">Đã nộp</th>
                <th style="text-align:right;">Còn nợ</th>
                <th>Ngày nộp</th>
                <th>Ghi chú</th>
                <th style="text-align:center; width:125px;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${rowsData.map((r) => `
                <tr class="exp-cmp-row" data-member="${this.escapeHtml(r.it.unitName)}" style="cursor:pointer;">
                  <td style="text-align:center; color:var(--text-muted);">${r.idx}</td>
                  <td><strong>${this.escapeHtml(r.it.unitName)}</strong></td>
                  <td style="text-align:right; font-weight:700; white-space:nowrap;">${r.it.expectedAmount > 0 ? this.formatMoney(r.it.expectedAmount) : '—'}</td>
                  <td>${this.escapeHtml(r.payerText)}</td>
                  <td>${r.payBadge}</td>
                  <td style="text-align:right; font-weight:700; color:var(--success); white-space:nowrap;">${this.formatMoney(r.paid)}</td>
                  <td style="text-align:right; font-weight:700; color:${r.remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; white-space:nowrap;">${this.formatMoney(r.remaining)}</td>
                  <td style="white-space:nowrap;">${this.escapeHtml(r.paidDateText || '—')}</td>
                  <td style="color:var(--text-muted);">${this.escapeHtml(r.it.note || '')}</td>
                  <td style="text-align:center; white-space:nowrap;">
                    <button type="button" class="button button-outline button-sm btn-exp-edit-item" data-member="${this.escapeHtml(r.it.unitName)}" style="padding:2px 6px; font-size:0.72rem;" title="Chỉnh sửa thông tin đơn vị">
                      <i class="fa-solid fa-pen"></i>
                    </button>
                    ${r.remaining > 0 || r.it.expectedAmount <= 0 ? `
                      <button type="button" class="button button-primary button-sm btn-exp-collect" data-member="${this.escapeHtml(r.it.unitName)}" data-remaining="${r.remaining}" style="padding:2px 7px; font-size:0.72rem;">
                        Thu
                      </button>
                    ` : ''}
                    ${r.lastReceipt ? `
                      <button type="button" class="button button-outline button-sm btn-exp-receipt" data-receipt-id="${this.escapeHtml(r.lastReceipt.id)}" style="padding:2px 6px; font-size:0.72rem; color:#0284c7; border-color:#7dd3fc;" title="Xem phiếu thu">
                        <i class="fa-solid fa-print"></i>
                      </button>
                    ` : ''}
                  </td>
                </tr>
              `).join('')}
            </tbody>
            <tfoot style="position:sticky; bottom:0; background:var(--bg-card-subtle); font-weight:700;">
              <tr>
                <td colspan="2" style="text-align:right;">TỔNG CỘNG (${items.length} đơn vị):</td>
                <td style="text-align:right; color:var(--primary); white-space:nowrap;">${this.formatMoney(totalExpected)}</td>
                <td colspan="2"></td>
                <td style="text-align:right; color:var(--success); white-space:nowrap;">${this.formatMoney(totalCollected)}</td>
                <td style="text-align:right; color:var(--danger); white-space:nowrap;">${this.formatMoney(totalRemaining)}</td>
                <td colspan="3"></td>
              </tr>
            </tfoot>
          </table>
        </div>
      </div>
    `;

    document.body.appendChild(modal);
    const close = () => {
      document.removeEventListener('keydown', onEsc);
      modal.remove();
    };
    const onEsc = (e) => {
      if (e.key === 'Escape') close();
    };
    document.addEventListener('keydown', onEsc);
    modal.addEventListener('click', (e) => {
      if (e.target === modal) close();
    });
    modal.querySelector('#btn-close-exp-cmp').onclick = close;
    modal.querySelector('#btn-exp-cmp-excel').onclick = () => this.exportCampaignToExcel(campaign);
    modal.querySelector('#btn-exp-cmp-add-unit').onclick = () => {
      if (tabContainer) this.openAddCampaignItemModal(campaign, tabContainer);
    };
    modal.querySelectorAll('.btn-exp-edit-item').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const unitName = btn.getAttribute('data-member') || '';
        if (tabContainer) this.openEditCampaignItemModal(campaign, unitName, tabContainer);
      };
    });
    modal.querySelectorAll('.exp-cmp-row').forEach((tr) => {
      tr.ondblclick = () => {
        const unitName = tr.getAttribute('data-member') || '';
        const rowObj = rowsData.find((x) => x.it.unitName === unitName);
        if (!rowObj || tr.dataset.editing === '1') return;
        tr.dataset.editing = '1';
        const it = rowObj.it;
        tr.innerHTML = `
          <td style="text-align:center; color:var(--text-muted);">${rowObj.idx}</td>
          <td><input type="text" class="form-control exp-inline-unit" value="${this.escapeHtml(it.unitName)}" style="padding:3px 6px; font-size:0.78rem; font-weight:700;"></td>
          <td><input type="text" class="form-control exp-inline-expected" value="${this.formatNumberDots(it.expectedAmount)}" style="padding:3px 6px; font-size:0.78rem; text-align:right; font-weight:700; min-width:95px;"></td>
          <td><input type="text" class="form-control exp-inline-signer" value="${this.escapeHtml(it.signer || '')}" placeholder="Đại diện" style="padding:3px 6px; font-size:0.78rem;"></td>
          <td>${rowObj.payBadge}</td>
          <td style="text-align:right; font-weight:700; color:var(--success); white-space:nowrap;">${this.formatMoney(rowObj.paid)}</td>
          <td style="text-align:right; font-weight:700; color:${rowObj.remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; white-space:nowrap;">${this.formatMoney(rowObj.remaining)}</td>
          <td style="white-space:nowrap;">${this.escapeHtml(rowObj.paidDateText || '—')}</td>
          <td><input type="text" class="form-control exp-inline-note" value="${this.escapeHtml(it.note || '')}" placeholder="Ghi chú" style="padding:3px 6px; font-size:0.78rem;"></td>
          <td style="text-align:center; white-space:nowrap;">
            <button type="button" class="button button-primary button-sm btn-exp-inline-save" style="padding:2px 8px; font-size:0.72rem;" title="Lưu (Enter)">
              <i class="fa-solid fa-check"></i> Lưu
            </button>
            <button type="button" class="button button-outline button-sm btn-exp-inline-cancel" style="padding:2px 6px; font-size:0.72rem;" title="Hủy (Esc)">
              <i class="fa-solid fa-xmark"></i>
            </button>
          </td>
        `;
        const expInput = tr.querySelector('.exp-inline-expected');
        this.bindMoneyInput(expInput);
        const unitInput = tr.querySelector('.exp-inline-unit');
        unitInput?.focus();
        unitInput?.select();

        const saveInline = () => {
          if (!Array.isArray(campaign.items)) {
            campaign.items = this.getCampaignItemsNormalized(campaign);
          }
          const targetItem = campaign.items.find((x) => x.unitName === unitName);
          if (!targetItem) return;
          const newUnit = unitInput?.value?.trim() || '';
          if (!newUnit) {
            this.showToast('Tên đơn vị không được để trống.', 'error');
            return;
          }
          if (newUnit !== unitName) {
            const dup = campaign.items.some((x) => x !== targetItem && x.unitName.trim().toLowerCase() === newUnit.toLowerCase());
            if (dup) {
              this.showToast(`Đơn vị "${newUnit}" đã tồn tại trong đợt thu này.`, 'error');
              return;
            }
            targetItem.unitName = newUnit;
            if (Array.isArray(campaign.members)) {
              campaign.members = campaign.members.map((m) => (m === unitName ? newUnit : m));
            }
            (this.fundData.fund_receipts || []).forEach((r) => {
              if (r.campaignId === campaign.id && r.memberName === unitName) {
                r.memberName = newUnit;
              }
            });
          }
          targetItem.expectedAmount = this.parseFormattedNumber(expInput?.value);
          targetItem.signer = tr.querySelector('.exp-inline-signer')?.value?.trim() || '';
          targetItem.note = tr.querySelector('.exp-inline-note')?.value?.trim() || '';
          this.saveFundLocal();
          if (tabContainer) this.renderFundTab(tabContainer);
          this.showToast(`Đã cập nhật "${newUnit}"!`, 'success');
        };

        tr.querySelector('.btn-exp-inline-save').onclick = (e) => {
          e.stopPropagation();
          saveInline();
        };
        tr.querySelector('.btn-exp-inline-cancel').onclick = (e) => {
          e.stopPropagation();
          this.openExpandedCampaignTableModal(campaign, tabContainer);
        };
        tr.querySelectorAll('input').forEach((inp) => {
          inp.addEventListener('keydown', (ev) => {
            if (ev.key === 'Enter') {
              ev.preventDefault();
              saveInline();
            } else if (ev.key === 'Escape') {
              ev.stopPropagation();
              this.openExpandedCampaignTableModal(campaign, tabContainer);
            }
          });
        });
      };
    });
    modal.querySelectorAll('.btn-exp-collect').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const unitName = btn.getAttribute('data-member') || '';
        const rem = Number(btn.getAttribute('data-remaining') || 0);
        if (tabContainer) this.openRecordReceiptModal(campaign, unitName, rem, tabContainer);
      };
    });
    modal.querySelectorAll('.btn-exp-receipt').forEach((btn) => {
      btn.onclick = (e) => {
        e.stopPropagation();
        const rid = btn.getAttribute('data-receipt-id') || '';
        const rec = (this.fundData.fund_receipts || []).find((r) => r.id === rid);
        if (rec && tabContainer) this.openReceiptPreviewModal(rec, campaign, tabContainer);
      };
    });
  }

  // ==================== TẢI MẪU & NHẬP/XUẤT EXCEL QUỸ CHUNG ====================
  async downloadCampaignTemplateExcel() {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng để tạo file mẫu.', 'error');
      return;
    }
    const fSettings = this.getFundSettings();
    const wb = new window.ExcelJS.Workbook();
    const wsInfo = wb.addWorksheet('ThongTinDotThu');
    wsInfo.columns = [{ width: 28 }, { width: 52 }];
    wsInfo.addRow(['MẪU KHAI BÁO ĐỢT THU PHÍ / QUỸ CHUNG (MAIO)']);
    wsInfo.addRow(['Tên đợt thu (*)', 'Thu chi phí mặt bằng gửi xe công nhân']);
    wsInfo.addRow(['Tên Dự án / Đơn vị', fSettings.projectName]);
    wsInfo.addRow(['Hạn hoàn thành (DD/MM/YYYY)', '31/12/2026']);
    wsInfo.addRow(['Mô tả / Ghi chú đợt thu', `${fSettings.defaultDescription} | Điền chi tiết từng đơn vị ở sheet DanhSachThuPhi`]);

    const wsList = wb.addWorksheet('DanhSachThuPhi');
    wsList.columns = [
      { width: 7 },
      { width: 24 },
      { width: 24 },
      { width: 22 },
      { width: 22 },
      { width: 34 },
    ];
    wsList.addRow(['BẢNG TỔNG HỢP THEO DÕI THU PHÍ / QUỸ THEO ĐƠN VỊ']);
    const hdr = wsList.addRow([
      'STT',
      'Đơn vị thi công (*)',
      'Thành tiền phải thu (VNĐ)',
      'Đại diện',
      'Số tiền đã nộp (VNĐ)',
      'Ghi chú',
    ]);
    hdr.height = 30;
    hdr.eachCell((cell) => {
      cell.font = { bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF0284C7' } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    });

    const samples = [
      [1, 'TID', 2100000, 'Trần Văn Thắng', 0, 'Đủ thông tin, đã ký'],
      [2, 'Trường Phát', 3500000, 'Mai Xuân Đạt', 3500000, 'Đã nộp đủ'],
      [3, 'NSH', 1200000, '', 0, 'Chờ đơn vị ký xác nhận'],
    ];
    samples.forEach((row) => {
      const r = wsList.addRow(row);
      [3, 5].forEach((ci) => {
        r.getCell(ci).numFmt = '#,##0';
      });
    });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = 'Mau_Nhap_Dot_Thu_Phi_Quy_MAIO.xlsx';
    a.click();
    URL.revokeObjectURL(url);
    this.showToast('Đã tải file mẫu Mau_Nhap_Dot_Thu_Phi_Quy_MAIO.xlsx!', 'success');
  }

  applyExcelBorder(cell, color = 'FFCBD5E1', style = 'thin') {
    cell.border = {
      top: { style, color: { argb: color } },
      left: { style, color: { argb: color } },
      bottom: { style, color: { argb: color } },
      right: { style, color: { argb: color } },
    };
  }

  styleExcelTitleBanner(ws, colCount, title, subtitle = '', bgArgb = 'FFE0F2FE', fgArgb = 'FF0F172A') {
    const titleRow = ws.addRow([title]);
    titleRow.height = 28;
    ws.mergeCells(titleRow.number, 1, titleRow.number, colCount);
    const tCell = titleRow.getCell(1);
    tCell.font = { name: 'Calibri', size: 13, bold: true, color: { argb: fgArgb } };
    tCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
    tCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    if (subtitle) {
      const subRow = ws.addRow([subtitle]);
      subRow.height = 20;
      ws.mergeCells(subRow.number, 1, subRow.number, colCount);
      const sCell = subRow.getCell(1);
      sCell.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF475569' } };
      sCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF8FAFC' } };
      sCell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
    }
  }

  styleExcelHeaderRow(row, bgArgb = 'FF0284C7') {
    row.height = 34;
    row.eachCell((cell) => {
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bgArgb } };
      cell.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
    });
  }

  makeSafeExcelSheetName(rawName, usedNames = new Set()) {
    const cleaned = String(rawName || 'Sheet')
      .replace(/[:\\/?*\[\]]/g, ' ')
      .replace(/\s+/g, ' ')
      .trim() || 'Sheet';
    let candidate = cleaned.slice(0, 31).trim();
    let idx = 2;
    while (usedNames.has(candidate.toLowerCase())) {
      const suffix = `_${idx}`;
      candidate = `${cleaned.slice(0, 31 - suffix.length).trim()}${suffix}`;
      idx += 1;
    }
    usedNames.add(candidate.toLowerCase());
    return candidate;
  }

  appendCampaignDetailWorksheet(wb, campaign, sheetName = 'DanhSachThuPhi') {
    const items = this.getCampaignItemsNormalized(campaign);
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);
    const wsList = wb.addWorksheet(sheetName);
    wsList.columns = [
      { width: 7 },
      { width: 24 },
      { width: 22 },
      { width: 22 },
      { width: 20 },
      { width: 22 },
      { width: 22 },
      { width: 18 },
      { width: 34 },
    ];
    this.styleExcelTitleBanner(
      wsList,
      9,
      `BẢNG TỔNG HỢP THEO DÕI: ${String(campaign.name || '').toUpperCase()}`,
      `Dự án: ${campaign.projectName || '—'} | Hạn hoàn thành: ${this.formatDateVN(campaign.dueDate)} | Ngày xuất: ${this.formatDateVN(todayIso())}`,
      'FFE0F2FE',
      'FF0C4A6E'
    );
    const hdr = wsList.addRow([
      'STT',
      'Đơn vị thi công',
      'Thành tiền phải thu (VNĐ)',
      'Người nộp',
      'Trạng thái thu tiền',
      'Số tiền đã nộp (VNĐ)',
      'Số tiền còn nợ (VNĐ)',
      'Ngày nộp',
      'Ghi chú rà soát',
    ]);
    this.styleExcelHeaderRow(hdr, 'FF0284C7');
    wsList.views = [{ state: 'frozen', ySplit: hdr.number }];
    wsList.autoFilter = { from: { row: hdr.number, column: 1 }, to: { row: hdr.number, column: 9 } };

    let totExp = 0;
    let totPaid = 0;
    let totRem = 0;
    items.forEach((it, idx) => {
      const unitReceipts = receipts.filter((r) => r.memberName === it.unitName);
      const paid = unitReceipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);
      const rem = Math.max(0, (Number(it.expectedAmount) || 0) - paid);
      const payStatus =
        it.expectedAmount <= 0 && paid <= 0
          ? 'Chưa có số liệu'
          : paid >= it.expectedAmount
            ? 'Đã nộp'
            : paid > 0
              ? 'Nộp thiếu'
              : 'Chưa nộp';
      const payerText =
        Array.from(new Set(unitReceipts.map((r) => r.payerDisplayName || r.payerSigner || '').filter(Boolean))).join(', ') ||
        it.signer ||
        '';
      const paidDateText = Array.from(
        new Set(unitReceipts.map((r) => (r.paidDate ? this.formatDateVN(r.paidDate) : '')).filter(Boolean))
      ).join(', ');

      totExp += Number(it.expectedAmount) || 0;
      totPaid += paid;
      totRem += rem;

      const row = wsList.addRow([
        idx + 1,
        it.unitName,
        it.expectedAmount || 0,
        payerText,
        payStatus,
        paid,
        rem,
        paidDateText,
        it.note || '',
      ]);
      row.height = 22;
      const zebraBg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
      row.eachCell((cell, ci) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraBg } };
        cell.alignment = {
          horizontal: ci === 1 || ci === 5 || ci === 8 ? 'center' : [3, 6, 7].includes(ci) ? 'right' : 'left',
          vertical: 'middle',
          wrapText: true,
        };
        this.applyExcelBorder(cell);
      });
      [3, 6, 7].forEach((ci) => {
        row.getCell(ci).numFmt = '#,##0';
      });
      const stCell = row.getCell(5);
      if (payStatus === 'Đã nộp') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
      } else if (payStatus === 'Nộp thiếu') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF92400E' } };
      } else if (payStatus === 'Chưa nộp') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
      }
      row.getCell(6).font = { name: 'Calibri', size: 10, bold: paid > 0, color: { argb: paid > 0 ? 'FF15803D' : 'FF64748B' } };
      row.getCell(7).font = { name: 'Calibri', size: 10, bold: rem > 0, color: { argb: rem > 0 ? 'FFB91C1C' : 'FF64748B' } };
    });

    const totRow = wsList.addRow([
      '',
      `TỔNG CỘNG (${items.length} đơn vị)`,
      totExp,
      '',
      '',
      totPaid,
      totRem,
      '',
      '',
    ]);
    totRow.height = 24;
    totRow.eachCell((cell, ci) => {
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      cell.alignment = { horizontal: [3, 6, 7].includes(ci) ? 'right' : 'left', vertical: 'middle' };
      this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
    });
    [3, 6, 7].forEach((ci) => {
      totRow.getCell(ci).numFmt = '#,##0';
    });
    return { itemsCount: items.length, totExp, totPaid, totRem };
  }

  async exportCampaignToExcel(campaign) {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng để xuất file.', 'error');
      return;
    }
    const wb = new window.ExcelJS.Workbook();
    const wsInfo = wb.addWorksheet('ThongTinDotThu');
    wsInfo.columns = [{ width: 30 }, { width: 55 }];
    this.styleExcelTitleBanner(wsInfo, 2, 'BÁO CÁO TỔNG HỢP TIẾN ĐỘ ĐỢT THU PHÍ / QUỸ', '', 'FFE0F2FE', 'FF0C4A6E');
    [
      ['Tên đợt thu (*)', campaign.name || ''],
      ['Tên Dự án / Đơn vị', campaign.projectName || ''],
      ['Hạn hoàn thành (DD/MM/YYYY)', campaign.dueDate ? this.formatDateVN(campaign.dueDate) : ''],
      ['Mô tả / Ghi chú đợt thu', campaign.description || ''],
    ].forEach((pair) => {
      const r = wsInfo.addRow(pair);
      r.height = 22;
      r.getCell(1).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF334155' } };
      r.getCell(2).font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
      r.eachCell((c) => this.applyExcelBorder(c));
    });

    const { itemsCount } = this.appendCampaignDetailWorksheet(wb, campaign, 'DanhSachThuPhi');

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const safeName = this.removeAccents(campaign.name || 'Dot_Thu_Phi').replace(/[^a-z0-9]+/gi, '_').slice(0, 36);
    a.download = `Danh_sach_${safeName}_${todayIso()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất danh sách "${campaign.name}" (${itemsCount} đơn vị)!`, 'success');
  }

  openExportCampaignThuChiModal(campaign, opts = {}) {
    const linkOnly = Boolean(opts.linkOnly);
    const tabContainer = opts.tabContainer || null;
    document.getElementById('cmp-thuchi-export-modal')?.remove();
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);
    const receiptLedgerIds = new Set(receipts.map((r) => r.ledgerId).filter(Boolean));
    const ledger = Array.isArray(this.fundData.fund_ledger) ? this.fundData.fund_ledger : [];
    const cmpNameNorm = this.removeAccents(campaign.name || '');
    const cmpKeywords = cmpNameNorm
      .replace(/\d{1,4}[\/\-]\d{1,4}([\/\-]\d{1,4})?/g, ' ')
      .split(/[,;&:()\-]+/)
      .map((s) => s.trim())
      .flatMap((seg) => {
        const cleaned = seg
          .replace(/\b(chi phi|phan bo|thu chi phi|thu quy|dot|chung|mua sam|lap dat|thiet bi|cua|doan|trong qua trinh|thi cong|hang tuan|ngay)\b/g, ' ')
          .replace(/\s+/g, ' ')
          .trim();
        return cleaned.length >= 4 ? [cleaned] : [];
      });

    // Chỉ lấy các khoản Chi thuộc đợt này hoặc chưa gắn vào đợt nào; bỏ qua các phiếu đã gắn cho đợt khác
    const expenseTxs = ledger.filter((tx) => tx.type === 'Chi' && (!tx.campaignId || tx.campaignId === campaign.id));
    const isMatchedExpense = (tx) => {
      if (tx.campaignId === campaign.id) return true;
      if (tx.campaignId) return false;
      const hay = this.removeAccents(`${tx.category || ''} ${tx.content || ''} ${tx.note || ''}`);
      if (cmpNameNorm && hay.includes(cmpNameNorm)) return true;
      return cmpKeywords.some((kw) => {
        const words = kw.split(' ').filter((w) => w.length >= 3);
        if (words.length >= 2) {
          // Khớp ít nhất 2 từ liên tiếp hoặc cụm 2 từ đặc trưng (vd: "che nuoc", "gui xe", "pccc", "bao ve")
          for (let i = 0; i < words.length - 1; i++) {
            if (hay.includes(`${words[i]} ${words[i + 1]}`)) return true;
          }
        }
        return kw.length >= 4 && hay.includes(kw);
      });
    };

    const items = this.getCampaignItemsNormalized(campaign);
    const totalExpected = items.reduce((s, it) => s + (Number(it.expectedAmount) || 0), 0);
    const totalCollected = receipts.reduce((s, r) => s + (Number(r.amount) || 0), 0);

    const modal = document.createElement('div');
    modal.id = 'cmp-thuchi-export-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '9996';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 95vw; max-height: 88vh; display: flex; flex-direction: column; padding: 18px;">
        <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:10px;">
          <h3 style="margin:0; font-size:1rem;"><i class="fa-solid fa-scale-balanced" style="color:#059669; margin-right:6px;"></i>Xuất Báo cáo Thu - Chi: ${this.escapeHtml(campaign.name)}</h3>
          <button type="button" class="btn-close-cmp-tc" style="background:none; border:none; font-size:1.35rem; cursor:pointer; color:var(--text-muted);">&times;</button>
        </div>
        <div style="display:grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap:8px; margin-bottom:12px;">
          <div style="padding:8px 10px; border-radius:8px; background:var(--bg-card-subtle); font-size:0.78rem;">
            <div style="color:var(--text-muted);">Phải thu đợt</div>
            <strong style="color:var(--primary); font-size:0.92rem;">${this.formatMoney(totalExpected)}</strong>
          </div>
          <div style="padding:8px 10px; border-radius:8px; background:var(--success-subtle); font-size:0.78rem;">
            <div style="color:var(--text-muted);">Đã thu (${receipts.length} phiếu)</div>
            <strong style="color:var(--success); font-size:0.92rem;">${this.formatMoney(totalCollected)}</strong>
          </div>
          <div style="padding:8px 10px; border-radius:8px; background:var(--danger-subtle); font-size:0.78rem;">
            <div style="color:var(--text-muted);">Đã chi (đang chọn)</div>
            <strong id="cmp-tc-exp-sum" style="color:var(--danger); font-size:0.92rem;">0 đ</strong>
          </div>
        </div>
        <div style="font-size:0.8rem; font-weight:700; margin-bottom:4px;">Các khoản Chi thuộc đợt này &amp; khoản Chi chưa phân loại đợt:</div>
        <div style="font-size:0.73rem; color:var(--text-muted); margin-bottom:6px;">Các phiếu đã gắn cho đợt thu khác sẽ không hiển thị ở đây (nếu cần chuyển nhóm quỹ, hãy sửa riêng từng phiếu trong Sổ Nhật ký).</div>
        <div style="border:1px solid var(--border-color); border-radius:8px; overflow-y:auto; flex:1; max-height:280px;">
          ${expenseTxs.length === 0 ? `
            <div style="padding:18px; text-align:center; color:var(--text-muted); font-size:0.8rem;">Không có khoản Chi nào thuộc đợt này hoặc chưa gắn đợt.</div>
          ` : expenseTxs.map((tx) => {
            const checked = isMatchedExpense(tx);
            const isLinked = tx.campaignId === campaign.id;
            return `
              <label style="display:flex; align-items:center; gap:10px; padding:7px 10px; border-bottom:1px solid var(--border-color); cursor:pointer; font-size:0.8rem;">
                <input type="checkbox" class="cmp-tc-exp-chk" value="${this.escapeHtml(tx.id)}" data-amt="${Number(tx.amount) || 0}" ${checked ? 'checked' : ''} style="cursor:pointer;">
                <span style="min-width:78px; color:var(--text-muted);">${this.formatDateVN(tx.date)}</span>
                <span style="min-width:76px; font-weight:700;">${this.escapeHtml(tx.voucherNo || '')}</span>
                <span style="flex:1; min-width:0; overflow:hidden; text-overflow:ellipsis; white-space:nowrap;" title="${this.escapeHtml(`${tx.category ? `[${tx.category}] ` : ''}${tx.content || ''}`)}">${this.escapeHtml(tx.content || tx.category || '')}${tx.category && tx.content ? ` <span style="color:var(--text-muted); font-size:0.73rem;">(${this.escapeHtml(tx.category)})</span>` : ''}</span>
                <span style="font-size:0.7rem; padding:1px 6px; border-radius:999px; ${isLinked ? 'background:#dcfce7; color:#15803d; font-weight:700;' : 'background:var(--bg-card-subtle); color:var(--text-muted);'}">${isLinked ? 'Thuộc đợt này' : 'Chưa gắn đợt'}</span>
                <strong style="color:var(--danger); white-space:nowrap;">${this.formatMoney(tx.amount)}</strong>
              </label>
            `;
          }).join('')}
        </div>
        <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:8px; margin-top:12px; padding-top:10px; border-top:1px solid var(--border-color);">
          <label style="display:flex; align-items:center; gap:6px; font-size:0.78rem; color:var(--text-secondary); cursor:pointer;">
            <input type="checkbox" id="cmp-tc-save-link" checked style="cursor:pointer;">
            <span>Lưu gắn các khoản Chi đã chọn vào đợt thu này</span>
          </label>
          <div style="display:flex; gap:8px;">
            <button type="button" class="button button-outline button-sm btn-close-cmp-tc">Hủy</button>
            <button type="button" id="cmp-tc-export-btn" class="button button-primary button-sm" style="background:#059669; border-color:#059669;">
              <i class="fa-solid ${linkOnly ? 'fa-floppy-disk' : 'fa-file-excel'}"></i> ${linkOnly ? 'Lưu gắn phiếu chi' : 'Xuất Báo cáo Thu - Chi (.xlsx)'}
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    const closeModal = () => modal.remove();
    modal.querySelectorAll('.btn-close-cmp-tc').forEach((b) => b.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => { if (e.target === modal) closeModal(); });

    const updateExpSum = () => {
      let sum = 0;
      modal.querySelectorAll('.cmp-tc-exp-chk:checked').forEach((c) => { sum += Number(c.getAttribute('data-amt') || 0); });
      const sumEl = modal.querySelector('#cmp-tc-exp-sum');
      if (sumEl) sumEl.textContent = this.formatMoney(sum);
    };
    updateExpSum();
    modal.querySelectorAll('.cmp-tc-exp-chk').forEach((c) => c.addEventListener('change', updateExpSum));

    modal.querySelector('#cmp-tc-export-btn')?.addEventListener('click', async () => {
      const selectedExpIds = new Set(Array.from(modal.querySelectorAll('.cmp-tc-exp-chk:checked')).map((c) => c.value));
      if (linkOnly || modal.querySelector('#cmp-tc-save-link')?.checked) {
        ledger.forEach((tx) => {
          if (tx.type !== 'Chi') return;
          if (selectedExpIds.has(tx.id)) tx.campaignId = campaign.id;
          else if (tx.campaignId === campaign.id) tx.campaignId = '';
        });
        this.saveFundLocal();
      }
      if (!linkOnly) {
        await this.exportCampaignThuChiReportExcel(campaign, selectedExpIds, receiptLedgerIds);
      } else {
        this.showToast(`Đã cập nhật ${selectedExpIds.size} phiếu chi cho đợt "${campaign.name}"!`, 'success');
      }
      closeModal();
      if (linkOnly && tabContainer) this.renderFundTab(tabContainer);
    });
  }

  async exportCampaignThuChiReportExcel(campaign, selectedExpIds = new Set(), receiptLedgerIds = new Set()) {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const wb = new window.ExcelJS.Workbook();
    const items = this.getCampaignItemsNormalized(campaign);
    const receipts = (this.fundData.fund_receipts || []).filter((r) => r.campaignId === campaign.id);
    const ledger = Array.isArray(this.fundData.fund_ledger) ? this.fundData.fund_ledger : [];

    // Gom các giao dịch Thu & Chi thuộc đợt thu này
    const txRows = [];
    receipts.forEach((r) => {
      const linkedTx = r.ledgerId ? ledger.find((tx) => tx.id === r.ledgerId) : null;
      txRows.push({
        date: r.paidDate || linkedTx?.date || '',
        voucherNo: r.receiptNo || linkedTx?.voucherNo || '',
        type: 'Thu',
        category: linkedTx?.category || 'Thu quỹ theo đợt',
        party: r.memberName || linkedTx?.party || '',
        content: linkedTx?.content || `${campaign.name} — ${r.memberName || ''}`,
        income: Number(r.amount) || 0,
        expense: 0,
        note: r.note || r.method || '',
      });
    });
    ledger.forEach((tx) => {
      if (tx.type === 'Chi' && (selectedExpIds.has(tx.id) || tx.campaignId === campaign.id)) {
        txRows.push({
          date: tx.date || '',
          voucherNo: tx.voucherNo || '',
          type: 'Chi',
          category: tx.category || 'Chi thực hiện',
          party: tx.party || '',
          content: tx.content || '',
          income: 0,
          expense: Number(tx.amount) || 0,
          note: tx.note || '',
        });
      } else if (tx.type === 'Thu' && tx.campaignId === campaign.id && !receiptLedgerIds.has(tx.id)) {
        txRows.push({
          date: tx.date || '',
          voucherNo: tx.voucherNo || '',
          type: 'Thu',
          category: tx.category || 'Thu bổ sung',
          party: tx.party || '',
          content: tx.content || '',
          income: Number(tx.amount) || 0,
          expense: 0,
          note: tx.note || '',
        });
      }
    });
    txRows.sort((a, b) => String(a.date).localeCompare(String(b.date)));

    const totalExpected = items.reduce((s, it) => s + (Number(it.expectedAmount) || 0), 0);
    const totalIncome = txRows.reduce((s, t) => s + t.income, 0);
    const totalExpense = txRows.reduce((s, t) => s + t.expense, 0);
    const balance = totalIncome - totalExpense;
    const remaining = Math.max(0, totalExpected - totalIncome);

    const fullBorder = {
      top: { style: 'thin', color: { argb: 'FF334155' } },
      left: { style: 'thin', color: { argb: 'FF334155' } },
      bottom: { style: 'thin', color: { argb: 'FF334155' } },
      right: { style: 'thin', color: { argb: 'FF334155' } },
    };

    // Sheet 1: TongHopThuChi
    const wsSum = wb.addWorksheet('TongHopThuChi');
    wsSum.columns = [{ width: 7 }, { width: 24 }, { width: 16 }, { width: 10 }, { width: 22 }, { width: 16 }, { width: 24 }];
    wsSum.mergeCells('A1:G1');
    const rTitle = wsSum.getRow(1);
    rTitle.height = 40;
    const cTitle = wsSum.getCell('A1');
    cTitle.value = `BÁO CÁO THU - CHI ĐỢT QUỸ: ${(campaign.name || '').toUpperCase()}`;
    cTitle.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    cTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E3A8A' } };
    cTitle.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    wsSum.mergeCells('A2:G2');
    const rSub = wsSum.getRow(2);
    rSub.height = 20;
    const cSub = wsSum.getCell('A2');
    cSub.value = campaign.projectName ? `Dự án: ${campaign.projectName}` : 'Báo cáo tổng hợp thu chi theo đợt quỹ';
    cSub.font = { name: 'Calibri', size: 10, italic: true, color: { argb: 'FF1E40AF' } };
    cSub.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFEFF6FF' } };
    cSub.alignment = { horizontal: 'center', vertical: 'middle' };

    const kpiRows = [
      { l1: 'Hạn hoàn thành', v1: campaign.dueDate ? this.formatDateVN(campaign.dueDate) : '—', bg1: 'FFF8FAFC', col1: 'FF0F172A', l2: 'Tổng phải thu', v2: totalExpected, bg2: 'FFF8FAFC', col2: 'FF0F172A' },
      { l1: 'Tổng đã thu thực tế', v1: totalIncome, bg1: 'FFECFDF5', col1: 'FF047857', l2: 'Tổng đã chi cho đợt', v2: totalExpense, bg2: 'FFFEF2F2', col2: 'FFB91C1C' },
      { l1: 'Tồn quỹ đợt (Thu - Chi)', v1: balance, bg1: 'FFEFF6FF', col1: 'FF1D4ED8', l2: 'Còn phải thu', v2: remaining, bg2: 'FFFFFBEB', col2: 'FFB45309' },
    ];
    kpiRows.forEach((k, idx) => {
      const rNum = 3 + idx;
      const r = wsSum.getRow(rNum);
      r.height = 22;
      wsSum.mergeCells(`A${rNum}:B${rNum}`);
      wsSum.mergeCells(`C${rNum}:D${rNum}`);
      wsSum.mergeCells(`F${rNum}:G${rNum}`);
      wsSum.getCell(rNum, 1).value = k.l1;
      wsSum.getCell(rNum, 3).value = k.v1;
      wsSum.getCell(rNum, 5).value = k.l2;
      wsSum.getCell(rNum, 6).value = k.v2;
      for (let cIdx = 1; cIdx <= 7; cIdx++) {
        const c = wsSum.getCell(rNum, cIdx);
        c.border = fullBorder;
        const isRightSide = cIdx >= 5;
        const bg = isRightSide ? k.bg2 : k.bg1;
        const fg = isRightSide ? k.col2 : k.col1;
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
        c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: (cIdx === 1 || cIdx === 5) ? 'FF334155' : fg } };
        if (cIdx === 3 || cIdx === 6) {
          if (typeof c.value === 'number') {
            c.numFmt = '#,##0';
            c.alignment = { horizontal: 'right', vertical: 'middle' };
          } else {
            c.alignment = { horizontal: 'center', vertical: 'middle' };
          }
        } else {
          c.alignment = { horizontal: 'left', vertical: 'middle' };
        }
      }
    });
    wsSum.addRow([]);

    const hRow = wsSum.addRow(['STT', 'Đơn vị / Nhà thầu', 'Phải thu', 'Đã thu', 'Còn phải thu', 'Tỷ lệ %', 'Ghi chú']);
    hRow.height = 26;
    hRow.eachCell((c) => {
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E40AF' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = fullBorder;
    });

    const paidByMember = new Map();
    receipts.forEach((r) => {
      const k = String(r.memberName || '').trim();
      paidByMember.set(k, (paidByMember.get(k) || 0) + (Number(r.amount) || 0));
    });

    const dStart = hRow.number + 1;
    items.forEach((it, idx) => {
      const expAmt = Number(it.expectedAmount) || 0;
      const paidAmt = paidByMember.get(String(it.unitName || '').trim()) || 0;
      const remAmt = Math.max(0, expAmt - paidAmt);
      const row = wsSum.addRow([idx + 1, it.unitName || '', expAmt, paidAmt, { formula: `MAX(0,C${dStart + idx}-D${dStart + idx})`, result: remAmt }, { formula: `IF(C${dStart + idx}>0,D${dStart + idx}/C${dStart + idx},0)`, result: expAmt > 0 ? paidAmt / expAmt : 0 }, it.note || '']);
      row.height = 21;
      const zebraBg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
      row.eachCell((c, cIdx) => {
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraBg } };
        c.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
        c.border = fullBorder;
        if (cIdx === 1) c.alignment = { horizontal: 'center', vertical: 'middle' };
        else if (cIdx >= 3 && cIdx <= 5) {
          c.numFmt = '#,##0';
          c.alignment = { horizontal: 'right', vertical: 'middle' };
          if (cIdx === 4 && paidAmt > 0) c.font = { name: 'Calibri', size: 10, color: { argb: 'FF047857' } };
          if (cIdx === 5 && remAmt > 0) c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
        } else if (cIdx === 6) {
          c.numFmt = '0%';
          c.alignment = { horizontal: 'center', vertical: 'middle' };
          c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: remAmt === 0 && expAmt > 0 ? 'FF047857' : 'FF334155' } };
        } else {
          c.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        }
      });
    });
    const dEnd = dStart + Math.max(0, items.length - 1);
    const totRow = wsSum.addRow(['', 'TỔNG CỘNG', items.length ? { formula: `SUM(C${dStart}:C${dEnd})` } : 0, items.length ? { formula: `SUM(D${dStart}:D${dEnd})` } : 0, items.length ? { formula: `SUM(E${dStart}:E${dEnd})` } : 0, items.length ? { formula: `IF(C${dEnd + 1}>0,D${dEnd + 1}/C${dEnd + 1},0)` } : 0, '']);
    totRow.height = 24;
    totRow.eachCell((c, cIdx) => {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E3A8A' } };
      if (cIdx === 2) c.alignment = { horizontal: 'center', vertical: 'middle' };
      if (cIdx >= 3 && cIdx <= 5) { c.numFmt = '#,##0'; c.alignment = { horizontal: 'right', vertical: 'middle' }; }
      if (cIdx === 6) { c.numFmt = '0%'; c.alignment = { horizontal: 'center', vertical: 'middle' }; }
      c.border = fullBorder;
    });

    // Sheet 2: ChiTietThuChi
    const wsDetail = wb.addWorksheet('ChiTietThuChi');
    wsDetail.columns = [{ width: 6 }, { width: 13 }, { width: 15 }, { width: 9 }, { width: 22 }, { width: 20 }, { width: 34 }, { width: 16 }, { width: 16 }, { width: 16 }, { width: 28 }];
    wsDetail.mergeCells('A1:K1');
    const drTitle = wsDetail.getRow(1);
    drTitle.height = 38;
    const dcTitle = wsDetail.getCell('A1');
    dcTitle.value = `SỔ CHI TIẾT THU - CHI ĐỢT: ${(campaign.name || '').toUpperCase()}`;
    dcTitle.font = { name: 'Calibri', size: 12, bold: true, color: { argb: 'FFFFFFFF' } };
    dcTitle.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF065F46' } };
    dcTitle.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };

    const dh = wsDetail.addRow(['STT', 'Ngày', 'Số chứng từ', 'Loại', 'Hạng mục', 'Đơn vị / Đối tượng', 'Nội dung', 'Thu', 'Chi', 'Tồn lũy kế', 'Ghi chú']);
    dh.height = 26;
    dh.eachCell((c) => {
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFFFFFFF' } };
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF047857' } };
      c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
      c.border = fullBorder;
    });

    const txStart = dh.number + 1;
    let running = 0;
    txRows.forEach((tx, idx) => {
      const rNum = txStart + idx;
      running += tx.income - tx.expense;
      const prevFormula = idx === 0 ? `H${rNum}-I${rNum}` : `J${rNum - 1}+H${rNum}-I${rNum}`;
      const r = wsDetail.addRow([
        idx + 1,
        tx.date ? this.formatDateVN(tx.date) : '',
        tx.voucherNo,
        tx.type,
        tx.category,
        tx.party,
        tx.content,
        tx.income || null,
        tx.expense || null,
        { formula: prevFormula, result: running },
        tx.note,
      ]);
      r.height = 21;
      const isChi = tx.type === 'Chi';
      const rowBg = isChi ? 'FFFEF2F2' : (idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF');
      r.eachCell((c, cIdx) => {
        c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBg } };
        c.font = { name: 'Calibri', size: 10, color: { argb: 'FF0F172A' } };
        c.border = fullBorder;
        if (cIdx === 1 || cIdx === 2) c.alignment = { horizontal: 'center', vertical: 'middle' };
        else if (cIdx === 4) {
          c.alignment = { horizontal: 'center', vertical: 'middle' };
          c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: isChi ? 'FFB91C1C' : 'FF047857' } };
        } else if (cIdx >= 8 && cIdx <= 10) {
          c.numFmt = '#,##0';
          c.alignment = { horizontal: 'right', vertical: 'middle' };
          if (cIdx === 8 && tx.income > 0) c.font = { name: 'Calibri', size: 10, color: { argb: 'FF047857' } };
          if (cIdx === 9 && tx.expense > 0) c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
          if (cIdx === 10) c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E3A8A' } };
        } else {
          c.alignment = { horizontal: 'left', vertical: 'middle', wrapText: true };
        }
      });
    });
    const txEnd = txStart + Math.max(0, txRows.length - 1);
    const dtRow = wsDetail.addRow([
      '', '', '', '', '', '', 'TỔNG CỘNG',
      txRows.length ? { formula: `SUM(H${txStart}:H${txEnd})` } : 0,
      txRows.length ? { formula: `SUM(I${txStart}:I${txEnd})` } : 0,
      txRows.length ? { formula: `H${txEnd + 1}-I${txEnd + 1}` } : 0,
      '',
    ]);
    dtRow.height = 24;
    dtRow.eachCell((c, cIdx) => {
      c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFD1FAE5' } };
      c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF065F46' } };
      if (cIdx === 7) c.alignment = { horizontal: 'center', vertical: 'middle' };
      if (cIdx >= 8 && cIdx <= 10) { c.numFmt = '#,##0'; c.alignment = { horizontal: 'right', vertical: 'middle' }; }
      if (cIdx === 9) c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
      c.border = fullBorder;
    });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const safeName = this.removeAccents(campaign.name || 'Dot_Thu_Phi').replace(/[^a-z0-9]+/gi, '_').slice(0, 36);
    a.download = `Bao_cao_ThuChi_${safeName}_${todayIso()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất Báo cáo Thu - Chi đợt "${campaign.name}"!`, 'success');
  }

  async importCampaignFromExcel(file, tabContainer) {
    if (!window.XLSX) {
      this.showToast('Thư viện SheetJS chưa sẵn sàng.', 'error');
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });

      let campaignName = file.name.replace(/\.(xlsx|xls|csv)$/i, '');
      let projectName = '';
      let dueDate = addMonthsIso(todayIso(), 1);
      let description = '';

      let hasInfoCampaignName = false;
      if (wb.SheetNames.includes('ThongTinDotThu')) {
        const infoRows = window.XLSX.utils.sheet_to_json(wb.Sheets['ThongTinDotThu'], { header: 1, defval: '' });
        infoRows.forEach((r) => {
          const k = this.removeAccents(String(r?.[0] || ''));
          const v = String(r?.[1] ?? '').trim();
          if (k.includes('ten dot thu') && v) {
            campaignName = v;
            hasInfoCampaignName = true;
          }
          if (k.includes('du an') && v) projectName = v;
          if (k.includes('han hoan thanh') && r?.[1] !== undefined && r?.[1] !== '') {
            const parsedDue = this.parseFlexibleDateToIso(r[1]);
            if (parsedDue) dueDate = parsedDue;
          }
          if (k.includes('mo ta') && v) description = v;
        });
      }

      const listSheetName =
        wb.SheetNames.find((n) => this.removeAccents(n).includes('danhsach')) ||
        wb.SheetNames.find((n) => this.removeAccents(n).includes('theo doi')) ||
        wb.SheetNames[0];
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[listSheetName], { header: 1, defval: '' });

      // Tìm dòng tiêu đề bảng danh sách đơn vị (phải có >= 3 ô và chứa cả Đơn vị/Thành viên lẫn cột số liệu)
      const hdrIdx = rows.findIndex((r) => {
        if (!Array.isArray(r)) return false;
        const nonEmpty = r.filter((c) => String(c ?? '').trim() !== '').length;
        if (nonEmpty < 3) return false;
        const j = this.removeAccents(r.join(' '));
        const hasUnit = j.includes('don vi') || j.includes('thanh vien');
        const hasMeasure = j.includes('chi phi') || j.includes('so thang') || j.includes('thanh tien') || j.includes('phai thu') || j.includes('da nop');
        return hasUnit && hasMeasure;
      });
      if (hdrIdx < 0) {
        this.showToast('Không tìm thấy dòng tiêu đề bảng ("Đơn vị thi công / Thành viên", "Chi phí", "Thành tiền"...) trong file Excel.', 'error');
        return;
      }

      // Kiểm tra các dòng phía trên tiêu đề nếu là file tổng hợp không có sheet ThongTinDotThu
      for (let r = 0; r < hdrIdx; r++) {
        const line = String((rows[r] || []).join(' ')).trim();
        const lineNorm = this.removeAccents(line);
        if (!hasInfoCampaignName && lineNorm.includes('bang tong hop')) {
          campaignName = line.replace(/\s+/g, ' ').slice(0, 90);
        }
        if (!projectName && lineNorm.includes('du an:')) {
          const m = line.match(/Dự án:\s*([^|]+)/i);
          if (m) projectName = m[1].trim();
        }
      }

      const hdr = rows[hdrIdx].map((c) => this.removeAccents(String(c || '').replace(/\s+/g, ' ').trim()));
      const findCol = (pred) => hdr.findIndex((h) => pred(h));
      const cUnit = findCol((h) => h.includes('don vi') || h.includes('thanh vien'));
      const cMonthly = findCol((h) => h.includes('chi phi') || h.includes('don gia'));
      const cMonths = findCol((h) => h.includes('so thang'));
      const cExpected = findCol((h) => h.includes('tinh dung') || h.includes('phai thu') || h.includes('thanh tien'));
      const cFrom = findCol((h) => h.includes('tu ngay'));
      const cTo = findCol((h) => h.includes('den ngay'));
      const cSigner = findCol((h) => h.includes('dai dien') || h.includes('nguoi ky') || h.includes('nguoi nop'));
      const cStatus = findCol((h) => h.includes('trang thai phieu'));
      const cPaid = findCol((h) => h.includes('da nop') || h.includes('da thu'));
      const cNote = findCol((h) => h.includes('ghi chu') || h.includes('ra soat'));

      const items = [];
      const newReceipts = [];
      const campaignId = `CMP-${Date.now()}`;

      const parseExcelNum = (v) => {
        if (typeof v === 'number') return Number.isFinite(v) ? v : 0;
        let s = String(v ?? '').trim().replace(/\s+/g, '');
        if (!s || s === '-' || s === '—') return 0;
        if (/^-?\d{1,3}(\.\d{3})+(,\d+)?$/.test(s)) s = s.replace(/\./g, '').replace(',', '.');
        else if (/^-?\d{1,3}(,\d{3})+(\.\d+)?$/.test(s)) s = s.replace(/,/g, '');
        else s = s.replace(/,/g, '');
        const n = parseFloat(s);
        return Number.isFinite(n) ? n : 0;
      };

      for (let i = hdrIdx + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const unitName = String(r[cUnit] ?? '').trim();
        const sttVal = String(r[0] ?? '').trim();
        if (!unitName || /^\d+\s*đơn vị/i.test(unitName) || this.removeAccents(unitName).startsWith('tong')) continue;
        if (!sttVal && items.length > 0 && this.removeAccents(unitName).includes('bao cao')) break;

        const monthlyFee = cMonthly >= 0 ? parseExcelNum(r[cMonthly]) : 0;
        const months = cMonths >= 0 ? parseExcelNum(r[cMonths]) : 0;
        const expectedAmount = (cExpected >= 0 ? parseExcelNum(r[cExpected]) : 0) || monthlyFee * months;
        const paidAmount = cPaid >= 0 ? parseExcelNum(r[cPaid]) : 0;

        const signerName = cSigner >= 0 ? String(r[cSigner] ?? '').trim() : '';
        items.push({
          unitName,
          monthlyFee,
          months,
          expectedAmount,
          fromDate: cFrom >= 0 ? this.parseFlexibleDateToIso(r[cFrom]) : '',
          toDate: cTo >= 0 ? this.parseFlexibleDateToIso(r[cTo]) : '',
          signer: signerName,
          voucherStatus: cStatus >= 0 && r[cStatus]
            ? String(r[cStatus]).trim()
            : (paidAmount > 0 && paidAmount >= expectedAmount ? 'Đã nộp đủ' : 'Đủ số liệu'),
          note: cNote >= 0 ? String(r[cNote] ?? '').trim() : '',
        });

        if (paidAmount > 0) {
          const nextNum = (this.fundData.fund_receipts || []).length + newReceipts.length + 1;
          newReceipts.push({
            id: `REC-${Date.now()}-${i}`,
            receiptNo: `PT-${new Date().getFullYear()}-${String(nextNum).padStart(3, '0')}`,
            campaignId,
            memberName: unitName,
            payerDisplayName: signerName || unitName,
            payerSigner: signerName,
            amount: paidAmount,
            paidDate: todayIso(),
            method: 'CK',
            note: `Nhập từ file ${file.name}`,
          });
        }
      }

      if (items.length === 0) {
        this.showToast('Không đọc được dòng đơn vị nào trong file Excel.', 'error');
        return;
      }

      this.fundData.fund_campaigns.unshift({
        id: campaignId,
        name: campaignName,
        projectName,
        amountPerPerson: 0,
        dueDate,
        description,
        items,
      });
      this.fundData.fund_receipts.push(...newReceipts);
      this.selectedCampaignId = campaignId;
      this.saveFundLocal();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã nhập đợt thu "${campaignName}" (${items.length} đơn vị)!`, 'success');
    } catch (err) {
      console.error('importCampaignFromExcel error:', err);
      this.showToast(`Lỗi đọc file Excel đợt thu: ${err.message || err}`, 'error');
    }
  }

  async exportFilteredFundReportExcel(ledgerStats) {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const f = this.fundLedgerFilter || {};
    const accounts = ledgerStats.accounts || [];
    const accMap = new Map(accounts.map((a) => [a.id, a]));
    const { filtered, sumThu, sumChi } = this.getFilteredFundLedgerRows(ledgerStats);
    const rowsAsc = [...filtered].reverse();
    const fSettings = this.getFundSettings();

    const wb = new window.ExcelJS.Workbook();
    const ws = wb.addWorksheet('Xuat_BaoCao');
    ws.columns = [
      { width: 6 },
      { width: 13 },
      { width: 12 },
      { width: 20 },
      { width: 24 },
      { width: 32 },
      { width: 22 },
      { width: 18 },
      { width: 24 },
    ];

    const accLabel = f.accountId && f.accountId !== 'all' ? (accMap.get(f.accountId)?.name || f.accountId) : 'Tất cả';
    const timeLabel = f.fromDate || f.toDate
      ? `${f.fromDate ? this.formatDateVN(f.fromDate) : '...'} → ${f.toDate ? this.formatDateVN(f.toDate) : '...'}`
      : 'Tất cả';

    this.styleExcelTitleBanner(
      ws,
      9,
      'BẢNG KÊ CHI TIẾT THU – CHI QUỸ & TÀI KHOẢN (THEO BỘ LỌC)',
      `Loại GD: [${f.type === 'all' ? 'Tất cả' : f.type}] | Quỹ/TK: [${accLabel}] | Danh mục: [${f.category === 'all' ? 'Tất cả' : f.category}] | Thời gian: [${timeLabel}] | Từ khóa: [${f.search || 'Không'}] | Ngày in: ${this.formatDateVN(todayIso())}`,
      'FFE2E8F0',
      'FF0F172A'
    );

    const hdr = ws.addRow([
      'STT',
      'Ngày GD',
      'Loại GD',
      'Tài khoản / Quỹ',
      'Danh mục thu chi',
      'Nội dung diễn giải',
      'Đối tượng / Người nhận',
      'Số tiền (VNĐ)',
      'Ghi chú',
    ]);
    this.styleExcelHeaderRow(hdr, 'FF1E3A5F');
    ws.views = [{ state: 'frozen', ySplit: hdr.number }];
    ws.autoFilter = { from: { row: hdr.number, column: 1 }, to: { row: hdr.number, column: 9 } };

    rowsAsc.forEach((tx, idx) => {
      const accName = accMap.get(tx.accountId)?.name || tx.accountId;
      const toAccName = tx.toAccountId ? (accMap.get(tx.toAccountId)?.name || tx.toAccountId) : '';
      const row = ws.addRow([
        idx + 1,
        this.formatDateVN(tx.date || ''),
        tx.type,
        toAccName ? `${accName} → ${toAccName}` : accName,
        tx.category || '',
        tx.content || '',
        tx.party || '',
        Number(tx.amount) || 0,
        tx.note || '',
      ]);
      row.height = 22;
      const zebraBg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
      row.eachCell((cell, ci) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraBg } };
        cell.alignment = {
          horizontal: [1, 2, 3].includes(ci) ? 'center' : ci === 8 ? 'right' : 'left',
          vertical: 'middle',
          wrapText: true,
        };
        this.applyExcelBorder(cell);
      });
      row.getCell(8).numFmt = '#,##0';
      const typeCell = row.getCell(3);
      if (tx.type === 'Thu') {
        typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
        typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
        row.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
      } else if (tx.type === 'Chi') {
        typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
        typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
        row.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
      } else {
        typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
        typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E40AF' } };
      }
    });

    const totRow = ws.addRow([
      '',
      '',
      '',
      '',
      '',
      `TỔNG CỘNG (${rowsAsc.length} giao dịch) — Thu: ${this.formatMoney(sumThu)} | Chi: ${this.formatMoney(sumChi)}`,
      'Chênh lệch:',
      sumThu - sumChi,
      '',
    ]);
    totRow.height = 24;
    totRow.eachCell((cell, ci) => {
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      cell.alignment = { horizontal: ci === 8 ? 'right' : 'left', vertical: 'middle' };
      this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
    });
    totRow.getCell(8).numFmt = '#,##0';

    ws.addRow([]);
    const sigHdr = ws.addRow(['', 'NGƯỜI LẬP BIỂU / THỦ QUỸ', '', '', '', '', 'PHÊ DUYỆT / CHỦ QUỸ', '', '']);
    sigHdr.font = { name: 'Calibri', size: 10, bold: true };
    const sigSub = ws.addRow(['', '(Ký, ghi rõ họ tên)', '', '', '', '', '(Ký, ghi rõ họ tên)', '', '']);
    sigSub.font = { name: 'Calibri', size: 9, italic: true, color: { argb: 'FF475569' } };
    ws.addRow([]);
    ws.addRow([]);
    if (fSettings.treasurerName || fSettings.receiptIssuer) {
      const sigName = ws.addRow(['', fSettings.treasurerName || fSettings.receiptIssuer || '', '', '', '', '', '', '', '']);
      sigName.font = { name: 'Calibri', size: 10, bold: true };
    }

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `BaoCao_ThuChi_Loc_${todayIso()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất báo cáo lọc (${rowsAsc.length} giao dịch)!`, 'success');
  }

  openExportFundModal() {
    const campaigns = this.fundData.fund_campaigns || [];
    document.getElementById('fin-export-fund-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'fin-export-fund-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-file-excel" style="color: #059669;"></i> Tùy chọn Xuất Sổ Quỹ Excel</h3>
          <button type="button" class="btn-close-exp" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-export-fund-opt" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 12px;">
          <label style="display: flex; align-items: flex-start; gap: 10px; padding: 10px 12px; border: 1px solid var(--border-color); border-radius: 10px; cursor: pointer; background: #f8fafc;">
            <input type="checkbox" id="exp-opt-ledger" checked style="margin-top: 3px; width: 16px; height: 16px;">
            <div>
              <div style="font-weight: 700; font-size: 0.88rem; color: var(--text-primary);">Sổ Quỹ & Nhật ký Thu – Chi</div>
              <div style="font-size: 0.76rem; color: var(--text-muted);">Gồm sheet <b>TaiKhoan_Quy</b> và <b>NhatKy_ThuChi</b> (tách riêng cột Tiền Thu / Tiền Chi, tô màu phân biệt, có dòng tổng cộng).</div>
            </div>
          </label>

          <div style="border: 1px solid var(--border-color); border-radius: 10px; padding: 10px 12px;">
            <label style="display: flex; align-items: flex-start; gap: 10px; cursor: pointer;">
              <input type="checkbox" id="exp-opt-campaigns" ${campaigns.length > 0 ? 'checked' : ''} ${campaigns.length === 0 ? 'disabled' : ''} style="margin-top: 3px; width: 16px; height: 16px;">
              <div>
                <div style="font-weight: 700; font-size: 0.88rem; color: var(--text-primary);">Bảng theo dõi các Đợt Thu Phí / Quỹ (${campaigns.length})</div>
                <div style="font-size: 0.76rem; color: var(--text-muted);">Thêm sheet <b>TongHop_DotThu</b> và từng sheet chi tiết theo dõi công nợ các đơn vị theo từng đợt thu.</div>
              </div>
            </label>

            ${campaigns.length > 0 ? `
              <div id="exp-cmp-list-wrap" style="margin-top: 10px; padding-top: 10px; border-top: 1px dashed var(--border-color);">
                <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 6px;">
                  <span style="font-size: 0.75rem; font-weight: 600; color: var(--text-secondary);">Chọn đợt thu cần xuất:</span>
                  <div style="display: flex; gap: 8px;">
                    <button type="button" id="exp-cmp-all" class="button button-outline button-sm" style="padding: 1px 8px; font-size: 0.72rem;">Chọn tất cả</button>
                    <button type="button" id="exp-cmp-none" class="button button-outline button-sm" style="padding: 1px 8px; font-size: 0.72rem;">Bỏ chọn</button>
                  </div>
                </div>
                <div style="max-height: 180px; overflow-y: auto; display: flex; flex-direction: column; gap: 5px; padding-right: 4px;">
                  ${campaigns.map((c) => {
                    const cSt = this.computeCampaignStats(c);
                    return `
                      <label style="display: flex; align-items: center; justify-content: space-between; gap: 8px; font-size: 0.78rem; padding: 5px 8px; border-radius: 6px; background: #f8fafc; cursor: pointer;">
                        <span style="display: flex; align-items: center; gap: 8px; min-width: 0;">
                          <input type="checkbox" class="exp-cmp-chk" value="${this.escapeHtml(c.id)}" checked>
                          <span style="font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;">${this.escapeHtml(c.name)}</span>
                        </span>
                        <span style="font-size: 0.72rem; color: var(--text-muted); white-space: nowrap;">${cSt.paidCount}/${cSt.totalMembers} ĐV (${cSt.pct}%)</span>
                      </label>
                    `;
                  }).join('')}
                </div>
              </div>
            ` : ''}
          </div>

          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 4px;">
            <button type="button" class="button button-outline btn-close-exp">Hủy</button>
            <button type="submit" class="button button-primary"><i class="fa-solid fa-download"></i> Xuất file Excel</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-exp').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    const cmpMaster = modal.querySelector('#exp-opt-campaigns');
    const cmpWrap = modal.querySelector('#exp-cmp-list-wrap');
    cmpMaster?.addEventListener('change', () => {
      if (cmpWrap) cmpWrap.style.display = cmpMaster.checked ? 'block' : 'none';
    });
    modal.querySelector('#exp-cmp-all')?.addEventListener('click', () => {
      modal.querySelectorAll('.exp-cmp-chk').forEach((c) => { c.checked = true; });
    });
    modal.querySelector('#exp-cmp-none')?.addEventListener('click', () => {
      modal.querySelectorAll('.exp-cmp-chk').forEach((c) => { c.checked = false; });
    });

    modal.querySelector('#form-export-fund-opt')?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const includeLedger = Boolean(modal.querySelector('#exp-opt-ledger')?.checked);
      const includeCampaigns = Boolean(modal.querySelector('#exp-opt-campaigns')?.checked);
      const campaignIds = Array.from(modal.querySelectorAll('.exp-cmp-chk:checked')).map((el) => el.value);
      if (!includeLedger && (!includeCampaigns || campaignIds.length === 0)) {
        this.showToast('Vui lòng chọn ít nhất 1 nội dung để xuất Excel.', 'warning');
        return;
      }
      close();
      await this.exportFundLedgerExcel({ includeLedger, includeCampaigns, campaignIds });
    });
  }

  async exportFundLedgerExcel(options = {}) {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const includeLedger = options.includeLedger !== false;
    const includeCampaigns = Boolean(options.includeCampaigns);
    const selectedCampaignIds = Array.isArray(options.campaignIds) ? options.campaignIds : [];

    const wb = new window.ExcelJS.Workbook();
    const usedSheetNames = new Set();
    const stats = this.computeFundLedgerStats();

    if (includeLedger) {
      const wsAcc = wb.addWorksheet(this.makeSafeExcelSheetName('TaiKhoan_Quy', usedSheetNames));
      wsAcc.columns = [
        { width: 14 },
        { width: 24 },
        { width: 16 },
        { width: 22 },
        { width: 17 },
        { width: 17 },
        { width: 17 },
        { width: 20 },
        { width: 30 },
      ];
      this.styleExcelTitleBanner(
        wsAcc,
        9,
        'QUẢN LÝ TÀI KHOẢN NGÂN HÀNG, QUỸ TIỀN MẶT & SỔ TIẾT KIỆM',
        `Ngày xuất: ${this.formatDateVN(todayIso())} | Tổng số dư hiện tại: ${this.formatMoney(stats.currentBalance)}`,
        'FFE0F2FE',
        'FF0C4A6E'
      );
      const accHdr = wsAcc.addRow([
        'Mã TK',
        'Tên Quỹ / Ngân hàng',
        'Loại hình',
        'Số TK / Số sổ',
        'Đầu kỳ (VNĐ)',
        'Tổng Thu (VNĐ)',
        'Tổng Chi (VNĐ)',
        'Số dư hiện tại (VNĐ)',
        'Ghi chú',
      ]);
      this.styleExcelHeaderRow(accHdr, 'FF0284C7');
      wsAcc.views = [{ state: 'frozen', ySplit: accHdr.number }];

      stats.accounts.forEach((a, idx) => {
        const r = wsAcc.addRow([
          a.code || a.id,
          a.name,
          a.type,
          a.accountNo || '',
          a.openingBalance || 0,
          a.inflow,
          a.outflow,
          a.currentBalance,
          a.note || '',
        ]);
        r.height = 22;
        const bg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
        r.eachCell((cell, ci) => {
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
          cell.alignment = {
            horizontal: ci === 1 || ci === 3 ? 'center' : [5, 6, 7, 8].includes(ci) ? 'right' : 'left',
            vertical: 'middle',
            wrapText: true,
          };
          this.applyExcelBorder(cell);
        });
        [5, 6, 7, 8].forEach((ci) => { r.getCell(ci).numFmt = '#,##0'; });
        r.getCell(6).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
        r.getCell(7).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
        r.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      });

      const sumAccInflow = stats.accounts.reduce((s, a) => s + (Number(a.inflow) || 0), 0);
      const sumAccOutflow = stats.accounts.reduce((s, a) => s + (Number(a.outflow) || 0), 0);
      const accTot = wsAcc.addRow([
        '',
        `TỔNG CỘNG (${stats.accounts.length} tài khoản)`,
        '',
        '',
        stats.opening,
        sumAccInflow,
        sumAccOutflow,
        stats.currentBalance,
        '',
      ]);
      accTot.height = 24;
      accTot.eachCell((cell, ci) => {
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
        cell.alignment = { horizontal: [5, 6, 7, 8].includes(ci) ? 'right' : 'left', vertical: 'middle' };
        this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
      });
      [5, 6, 7, 8].forEach((ci) => { accTot.getCell(ci).numFmt = '#,##0'; });
      accTot.getCell(6).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
      accTot.getCell(7).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };

      const wsLed = wb.addWorksheet(this.makeSafeExcelSheetName('NhatKy_ThuChi', usedSheetNames));
      wsLed.columns = [
        { width: 6 },
        { width: 13 },
        { width: 13 },
        { width: 20 },
        { width: 18 },
        { width: 24 },
        { width: 17 },
        { width: 17 },
        { width: 32 },
        { width: 20 },
        { width: 22 },
        { width: 19 },
        { width: 16 },
        { width: 2, hidden: true },
      ];
      this.styleExcelTitleBanner(
        wsLed,
        13,
        'SỔ NHẬT KÝ THU – CHI & CHUYỂN QUỸ NỘI BỘ HÀNG NGÀY',
        `Ngày xuất: ${this.formatDateVN(todayIso())} | Tổng Thu: ${this.formatMoney(stats.totalReceipts)} | Tổng Chi: ${this.formatMoney(stats.totalExpenses)} | Tồn quỹ hiện tại: ${this.formatMoney(stats.currentBalance)}`,
        'FFDCFCE7',
        'FF065F46'
      );

      const searchRow = wsLed.addRow(['🔍 TÌM KIẾM NHANH:', '', '', '', '← Gõ từ khóa (có dấu hoặc KHÔNG DẤU) vào ô C3, rồi lọc cột M = "Khớp" hoặc dùng mũi tên lọc trên tiêu đề!']);
      searchRow.height = 24;
      wsLed.mergeCells(searchRow.number, 1, searchRow.number, 2);
      wsLed.mergeCells(searchRow.number, 3, searchRow.number, 4);
      wsLed.mergeCells(searchRow.number, 5, searchRow.number, 13);
      for (let ci = 1; ci <= 13; ci += 1) {
        const c = searchRow.getCell(ci);
        if (ci === 3 || ci === 4) {
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFFFFFF' } };
          c.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          c.alignment = { horizontal: 'center', vertical: 'middle' };
          this.applyExcelBorder(c, 'FFD97706', 'medium');
        } else {
          c.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
          c.font = { name: 'Calibri', size: 9, bold: ci <= 2, italic: ci >= 5, color: { argb: ci <= 2 ? 'FF92400E' : 'FF78350F' } };
          c.alignment = { horizontal: 'left', vertical: 'middle' };
          this.applyExcelBorder(c, 'FFFCD34D', 'thin');
        }
      }

      const ledHdr = wsLed.addRow([
        'STT',
        'Ngày giao dịch',
        'Loại',
        'Quỹ / TK nguồn',
        'TK Nhận (chuyển)',
        'Danh mục thu chi',
        'Tiền Thu (VNĐ)',
        'Tiền Chi (VNĐ)',
        'Nội dung diễn giải',
        'Đối tượng / Người nhận',
        'Ghi chú',
        'Tồn quỹ lũy kế (VNĐ)',
        'Kết quả tìm kiếm',
      ]);
      this.styleExcelHeaderRow(ledHdr, 'FF059669');
      wsLed.views = [{ state: 'frozen', ySplit: ledHdr.number }];

      const accMap = new Map(stats.accounts.map((a) => [a.id, a]));
      const sortedAsc = [...(this.fundData.fund_ledger || [])].sort((a, b) => String(a.date || '').localeCompare(String(b.date || '')));
      let runBal = stats.opening;
      let sumThu = 0;
      let sumChi = 0;
      const firstDataRow = ledHdr.number + 1;

      sortedAsc.forEach((tx, idx) => {
        const amt = Number(tx.amount) || 0;
        const isThu = tx.type === 'Thu';
        const isChi = tx.type === 'Chi';
        if (isThu) {
          runBal += amt;
          sumThu += amt;
        } else if (isChi) {
          runBal -= amt;
          sumChi += amt;
        }
        const accLabel = accMap.get(tx.accountId)?.name || tx.accountId;
        const toAccLabel = tx.toAccountId ? accMap.get(tx.toAccountId)?.name || tx.toAccountId : '—';
        const noteText = tx.note || (tx.type === 'Chuyển quỹ' ? `Chuyển nội bộ: ${this.formatMoney(amt)}` : '');
        const rawHay = `${tx.voucherNo || ''} ${this.formatDateVN(tx.date || '')} ${tx.type} ${accLabel} ${toAccLabel} ${tx.category || ''} ${tx.content || ''} ${tx.party || ''} ${noteText}`;
        const searchIndex = `${rawHay.toLowerCase()} | ${this.removeAccents(rawHay)}`;

        const rowBg = isChi ? 'FFFEF2F2' : isThu ? 'FFFFFFFF' : 'FFEFF6FF';
        const r = wsLed.addRow([
          idx + 1,
          this.formatDateVN(tx.date || ''),
          tx.type,
          accLabel,
          toAccLabel,
          tx.category || '',
          isThu ? amt : null,
          isChi ? amt : null,
          tx.content || '',
          tx.party || '',
          noteText,
          runBal,
          null,
          searchIndex,
        ]);
        r.getCell(13).value = {
          formula: `IF(TRIM($C$${searchRow.number})="","—",IF(ISNUMBER(SEARCH(TRIM($C$${searchRow.number}),N${r.number})),"Khớp",""))`,
          result: '—',
        };
        r.height = 22;
        r.eachCell((cell, ci) => {
          if (ci > 13) return;
          cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: rowBg } };
          cell.alignment = {
            horizontal: [1, 2, 3, 13].includes(ci) ? 'center' : [7, 8, 12].includes(ci) ? 'right' : 'left',
            vertical: 'middle',
            wrapText: true,
          };
          this.applyExcelBorder(cell);
        });
        [7, 8, 12].forEach((ci) => { r.getCell(ci).numFmt = '#,##0'; });

        const typeCell = r.getCell(3);
        if (isThu) {
          typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
          typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
          r.getCell(7).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
        } else if (isChi) {
          typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
          typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
          r.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
        } else {
          typeCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDBEAFE' } };
          typeCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF1E40AF' } };
        }
        r.getCell(12).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      });

      const lastDataRow = Math.max(firstDataRow, ledHdr.number + sortedAsc.length);
      wsLed.autoFilter = { from: { row: ledHdr.number, column: 1 }, to: { row: lastDataRow, column: 13 } };

      const ledTot = wsLed.addRow([
        '',
        '',
        '',
        '',
        '',
        `TỔNG CỘNG (${sortedAsc.length} giao dịch)`,
        { formula: `SUBTOTAL(109,G${firstDataRow}:G${lastDataRow})`, result: sumThu },
        { formula: `SUBTOTAL(109,H${firstDataRow}:H${lastDataRow})`, result: sumChi },
        `Chênh lệch Thu - Chi: ${this.formatMoney(sumThu - sumChi)}`,
        '',
        '',
        runBal,
        '',
      ]);
      ledTot.height = 24;
      ledTot.eachCell((cell, ci) => {
        if (ci > 13) return;
        cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
        cell.alignment = { horizontal: [7, 8, 12].includes(ci) ? 'right' : 'left', vertical: 'middle' };
        this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
      });
      [7, 8, 12].forEach((ci) => { ledTot.getCell(ci).numFmt = '#,##0'; });
      ledTot.getCell(7).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
      ledTot.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FFB91C1C' } };
    }

    if (includeCampaigns) {
      const allCampaigns = this.fundData.fund_campaigns || [];
      const chosenRaw = selectedCampaignIds.length > 0
        ? allCampaigns.filter((c) => selectedCampaignIds.includes(c.id))
        : allCampaigns;
      const chosenCampaigns = this.getSortedCampaignEntries(chosenRaw).map((e) => e.cmp);

      if (chosenCampaigns.length > 0) {
        const wsSum = wb.addWorksheet(this.makeSafeExcelSheetName('TongHop_DotThu', usedSheetNames));
        wsSum.columns = [
          { width: 6 },
          { width: 36 },
          { width: 22 },
          { width: 15 },
          { width: 12 },
          { width: 12 },
          { width: 18 },
          { width: 18 },
          { width: 18 },
          { width: 12 },
        ];
        this.styleExcelTitleBanner(
          wsSum,
          10,
          'BẢNG TỔNG HỢP THEO DÕI CÁC ĐỢT THU PHÍ / QUỸ',
          `Ngày xuất: ${this.formatDateVN(todayIso())} | Số đợt thu: ${chosenCampaigns.length}`,
          'FFE0F2FE',
          'FF0C4A6E'
        );
        const sumHdr = wsSum.addRow([
          'STT',
          'Tên đợt thu phí / quỹ',
          'Dự án / Đơn vị',
          'Hạn hoàn thành',
          'Tổng ĐV',
          'Đã nộp đủ',
          'Tổng phải thu (VNĐ)',
          'Đã thu thực tế (VNĐ)',
          'Còn phải thu (VNĐ)',
          'Tiến độ',
        ]);
        this.styleExcelHeaderRow(sumHdr, 'FF0284C7');
        wsSum.views = [{ state: 'frozen', ySplit: sumHdr.number }];

        let allExp = 0;
        let allPaid = 0;
        let allRem = 0;
        chosenCampaigns.forEach((c, idx) => {
          const cst = this.computeCampaignStats(c);
          allExp += cst.totalExpected;
          allPaid += cst.totalPaid;
          allRem += cst.remaining;
          const r = wsSum.addRow([
            idx + 1,
            c.name || '',
            c.projectName || '',
            this.formatDateVN(c.dueDate || ''),
            cst.totalMembers,
            cst.paidCount,
            cst.totalExpected,
            cst.totalPaid,
            cst.remaining,
            `${cst.pct}%`,
          ]);
          r.height = 22;
          const bg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
          r.eachCell((cell, ci) => {
            cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
            cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: bg } };
            cell.alignment = {
              horizontal: [1, 4, 5, 6, 10].includes(ci) ? 'center' : [7, 8, 9].includes(ci) ? 'right' : 'left',
              vertical: 'middle',
              wrapText: true,
            };
            this.applyExcelBorder(cell);
          });
          [7, 8, 9].forEach((ci) => { r.getCell(ci).numFmt = '#,##0'; });
          r.getCell(8).font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF15803D' } };
          r.getCell(9).font = { name: 'Calibri', size: 10, bold: cst.remaining > 0, color: { argb: cst.remaining > 0 ? 'FFB91C1C' : 'FF64748B' } };
        });

        const allPct = allExp > 0 ? Math.round((allPaid / allExp) * 100) : 0;
        const sumTot = wsSum.addRow(['', `TỔNG CỘNG (${chosenCampaigns.length} đợt thu)`, '', '', '', '', allExp, allPaid, allRem, `${allPct}%`]);
        sumTot.height = 24;
        sumTot.eachCell((cell, ci) => {
          cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
          cell.alignment = { horizontal: ci === 10 ? 'center' : [7, 8, 9].includes(ci) ? 'right' : 'left', vertical: 'middle' };
          this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
        });
        [7, 8, 9].forEach((ci) => { sumTot.getCell(ci).numFmt = '#,##0'; });

        chosenCampaigns.forEach((c, idx) => {
          const shortTitle = this.removeAccents(c.name || `Dot_${idx + 1}`).replace(/[^a-zA-Z0-9 ]+/g, '').trim().replace(/\s+/g, '_');
          const sName = this.makeSafeExcelSheetName(`DotThu_${idx + 1}_${shortTitle}`, usedSheetNames);
          this.appendCampaignDetailWorksheet(wb, c, sName);
        });
      }
    }

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `So_Quy_Chung_MAIO_${todayIso()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast('Đã xuất file Excel Sổ Quỹ thành công!', 'success');
  }

  async importFundLedgerFromExcel(file, tabContainer) {
    if (!window.XLSX) {
      this.showToast('Thư viện SheetJS chưa sẵn sàng.', 'error');
      return;
    }
    try {
      const buf = await file.arrayBuffer();
      const wb = window.XLSX.read(buf, { type: 'array' });
      const sheetName =
        wb.SheetNames.find((n) => this.removeAccents(n).includes('nhatky')) ||
        wb.SheetNames.find((n) => this.removeAccents(n).includes('thu')) ||
        wb.SheetNames[0];
      const rows = window.XLSX.utils.sheet_to_json(wb.Sheets[sheetName], { header: 1, defval: '' });

      const hdrIdx = rows.findIndex((r) => {
        const j = this.removeAccents((r || []).join(' '));
        return j.includes('ngay giao dich') && j.includes('loai giao dich');
      });
      if (hdrIdx < 0) {
        this.showToast('Không tìm thấy bảng Nhật ký Thu - Chi chuẩn ("Ngày giao dịch", "Loại giao dịch").', 'error');
        return;
      }

      const hdr = rows[hdrIdx].map((c) => this.removeAccents(String(c || '').trim()));
      const findCol = (pred) => hdr.findIndex((h) => pred(h));
      const cDate = findCol((h) => h.includes('ngay giao dich'));
      const cType = findCol((h) => h.includes('loai giao dich'));
      const cAcc = findCol((h) => h.includes('tai khoan') || h.includes('quy nguon'));
      const cCat = findCol((h) => h.includes('danh muc'));
      const cToAcc = findCol((h) => h.includes('tk nhan'));
      const cAmt = findCol((h) => h.includes('so tien'));
      const cContent = findCol((h) => h.includes('noi dung'));
      const cParty = findCol((h) => h.includes('doi tuong') || h.includes('nguoi nhan'));
      const cNote = findCol((h) => h.includes('ghi chu'));

      const accByName = new Map((this.fundData.fund_accounts || []).map((a) => [this.removeAccents(a.name), a.id]));
      const defaultAccId = this.fundData.fund_accounts[0]?.id || 'TK-QUY-01';
      let added = 0;

      for (let i = hdrIdx + 1; i < rows.length; i++) {
        const r = rows[i] || [];
        const rawType = String(r[cType] ?? '').trim();
        const amt = Number(String(r[cAmt] ?? '').replace(/[^\d.-]/g, '')) || 0;
        if (!rawType || amt <= 0) continue;

        const date = String(r[cDate] ?? '').trim().slice(0, 10) || todayIso();
        const accName = String(r[cAcc] ?? '').trim();
        const accountId = accByName.get(this.removeAccents(accName)) || defaultAccId;
        const toAccName = cToAcc >= 0 ? String(r[cToAcc] ?? '').trim() : '';
        const toAccountId = toAccName && toAccName !== '-' ? (accByName.get(this.removeAccents(toAccName)) || '') : '';
        const type = /thu/i.test(rawType) ? 'Thu' : /chuy/i.test(rawType) ? 'Chuyển quỹ' : 'Chi';

        this.fundData.fund_ledger.push({
          id: `FL-${Date.now()}-${i}`,
          voucherNo: `${type === 'Thu' ? 'PT' : type === 'Chi' ? 'PC' : 'CK'}-IMP-${i}`,
          date,
          type,
          accountId,
          toAccountId,
          category: cCat >= 0 ? String(r[cCat] ?? '').trim() : 'Khác',
          amount: amt,
          content: cContent >= 0 ? String(r[cContent] ?? '').trim() : '',
          party: cParty >= 0 ? String(r[cParty] ?? '').trim() : '',
          note: cNote >= 0 ? String(r[cNote] ?? '').trim() : '',
        });
        added += 1;
      }

      if (added === 0) {
        this.showToast('Không có dòng giao dịch hợp lệ nào để nhập.', 'info');
        return;
      }
      this.saveFundLocal();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã nhập ${added} giao dịch vào Sổ Nhật ký Thu - Chi!`, 'success');
    } catch (err) {
      console.error('importFundLedgerFromExcel error:', err);
      this.showToast(`Lỗi đọc file Nhật ký: ${err.message || err}`, 'error');
    }
  }

  // ==================== MODAL TẠO ĐỢT THU / SỬA ĐƠN VỊ / THÊM TÀI KHOẢN ====================
  openAddFundAccountModal(tabContainer) {
    document.getElementById('fin-add-acc-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'fin-add-acc-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 480px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-building-columns" style="color: var(--primary);"></i> Thêm Tài khoản / Quỹ</h3>
          <button type="button" class="btn-close-acc" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-add-fund-acc" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group">
              <label>Mã TK</label>
              <input type="text" id="facc-code" class="form-control" value="TK-0${(this.fundData.fund_accounts || []).length + 1}" required>
            </div>
            <div class="finance-form-group">
              <label>Loại hình</label>
              <select id="facc-type" class="form-control">
                ${FUND_ACCOUNT_TYPES.map((t) => `<option value="${t}">${t}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Tên Quỹ / Ngân hàng *</label>
              <input type="text" id="facc-name" class="form-control" placeholder="VD: Vietcombank - Quỹ Dự án" required>
            </div>
            <div class="finance-form-group">
              <label>Số tài khoản / Số sổ</label>
              <input type="text" id="facc-no" class="form-control" placeholder="Số TK...">
            </div>
            <div class="finance-form-group">
              <label>Số dư đầu kỳ (VNĐ)</label>
              <input type="text" id="facc-open" class="form-control" value="0">
            </div>
            <div class="finance-form-group full">
              <label>Ghi chú</label>
              <input type="text" id="facc-note" class="form-control" placeholder="Ghi chú...">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-acc">Hủy</button>
            <button type="submit" class="button button-primary">Lưu Tài khoản</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-acc').forEach((b) => b.addEventListener('click', close));
    this.bindMoneyInput(modal.querySelector('#facc-open'));
    modal.querySelector('#form-add-fund-acc')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const code = modal.querySelector('#facc-code')?.value?.trim() || `TK-${Date.now()}`;
      const type = modal.querySelector('#facc-type')?.value || 'Quỹ nội bộ';
      const name = modal.querySelector('#facc-name')?.value?.trim() || '';
      const accountNo = modal.querySelector('#facc-no')?.value?.trim() || '';
      const openingBalance = this.parseFormattedNumber(modal.querySelector('#facc-open')?.value);
      const note = modal.querySelector('#facc-note')?.value?.trim() || '';
      if (!name) return;
      this.fundData.fund_accounts.push({ id: code, code, name, type, accountNo, openingBalance, note });
      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã thêm tài khoản "${name}"!`, 'success');
    });
  }

  openAddCampaignItemModal(campaign, tabContainer) {
    if (!Array.isArray(campaign.items)) {
      campaign.items = this.getCampaignItemsNormalized(campaign);
    }

    document.getElementById('fin-add-cmp-item-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'fin-add-cmp-item-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 500px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-plus-circle" style="color: var(--success);"></i> Thêm đơn vị vào đợt thu</h3>
          <button type="button" class="btn-close-aci" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-add-cmp-item" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên đơn vị / Thành viên *</label>
              <input type="text" id="aci-unit" class="form-control" placeholder="VD: Công ty ABC..." required>
            </div>
            <div class="finance-form-group">
              <label>Chi phí / tháng (VNĐ)</label>
              <input type="text" id="aci-monthly" class="form-control" placeholder="300.000" value="0">
            </div>
            <div class="finance-form-group">
              <label>Số tháng</label>
              <input type="number" id="aci-months" class="form-control" value="1" min="0">
            </div>
            <div class="finance-form-group full">
              <label>Thành tiền phải thu (VNĐ) *</label>
              <input type="text" id="aci-expected" class="form-control" value="0" required style="font-weight: 700;">
            </div>
            <div class="finance-form-group">
              <label>Từ ngày</label>
              <input type="date" id="aci-from" class="form-control" value="${todayIso()}">
            </div>
            <div class="finance-form-group">
              <label>Đến ngày</label>
              <input type="date" id="aci-to" class="form-control" value="${campaign.dueDate || ''}">
            </div>
            <div class="finance-form-group">
              <label>Đại diện xác nhận</label>
              <input type="text" id="aci-signer" class="form-control" placeholder="Họ tên người ký...">
            </div>
            <div class="finance-form-group">
              <label>Trạng thái phiếu</label>
              <select id="aci-status" class="form-control">
                ${FUND_VOUCHER_STATUSES.map((st) => `<option value="${st}">${st}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Ghi chú rà soát</label>
              <input type="text" id="aci-note" class="form-control" placeholder="Ghi chú...">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-aci">Hủy</button>
            <button type="submit" class="button button-primary" style="background: var(--success); border-color: var(--success);">Thêm đơn vị</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-aci').forEach((b) => b.addEventListener('click', close));
    const mEl = modal.querySelector('#aci-monthly');
    const nEl = modal.querySelector('#aci-months');
    const eEl = modal.querySelector('#aci-expected');
    this.bindMoneyInput(mEl);
    this.bindMoneyInput(eEl);
    const autoCalc = () => {
      const m = this.parseFormattedNumber(mEl?.value);
      const n = Number(nEl?.value) || 0;
      if (eEl && m > 0 && n > 0) eEl.value = this.formatNumberDots(m * n);
    };
    mEl?.addEventListener('input', autoCalc);
    nEl?.addEventListener('input', autoCalc);

    modal.querySelector('#form-add-cmp-item')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const unitName = modal.querySelector('#aci-unit')?.value?.trim() || '';
      if (!unitName) {
        this.showToast('Vui lòng nhập Tên đơn vị / Thành viên.', 'error');
        return;
      }
      if (campaign.items.some((x) => x.unitName.toLowerCase() === unitName.toLowerCase())) {
        this.showToast(`Đơn vị "${unitName}" đã có trong đợt thu này.`, 'error');
        return;
      }
      campaign.items.push({
        unitName,
        monthlyFee: this.parseFormattedNumber(mEl?.value),
        months: Number(nEl?.value) || 0,
        expectedAmount: this.parseFormattedNumber(eEl?.value),
        fromDate: modal.querySelector('#aci-from')?.value || '',
        toDate: modal.querySelector('#aci-to')?.value || '',
        signer: modal.querySelector('#aci-signer')?.value?.trim() || '',
        voucherStatus: modal.querySelector('#aci-status')?.value || 'Đủ số liệu - Chưa ký',
        note: modal.querySelector('#aci-note')?.value?.trim() || '',
      });
      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã thêm "${unitName}" vào đợt thu!`, 'success');
    });
  }

  openEditCampaignItemModal(campaign, unitName, tabContainer) {
    if (!Array.isArray(campaign.items)) {
      campaign.items = this.getCampaignItemsNormalized(campaign);
    }
    const item = campaign.items.find((x) => x.unitName === unitName);
    if (!item) return;

    document.getElementById('fin-edit-cmp-item-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'fin-edit-cmp-item-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10050';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 500px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;">Cập nhật phiếu: ${this.escapeHtml(unitName)}</h3>
          <button type="button" class="btn-close-eci" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-edit-cmp-item" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên đơn vị / Thành viên *</label>
              <input type="text" id="eci-unit" class="form-control" value="${this.escapeHtml(item.unitName)}" required style="font-weight: 700;">
            </div>
            <div class="finance-form-group full">
              <label>Thành tiền phải thu (VNĐ)</label>
              <input type="text" id="eci-expected" class="form-control" value="${this.formatNumberDots(item.expectedAmount)}" style="font-weight: 700;">
            </div>
            <div class="finance-form-group">
              <label>Đại diện xác nhận</label>
              <input type="text" id="eci-signer" class="form-control" value="${this.escapeHtml(item.signer || '')}">
            </div>
            <div class="finance-form-group">
              <label>Trạng thái phiếu</label>
              <select id="eci-status" class="form-control">
                ${FUND_VOUCHER_STATUSES.map((st) => `<option value="${st}" ${item.voucherStatus === st ? 'selected' : ''}>${st}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Ghi chú rà soát</label>
              <input type="text" id="eci-note" class="form-control" value="${this.escapeHtml(item.note || '')}">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-eci">Hủy</button>
            <button type="submit" class="button button-primary">Lưu thay đổi</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-eci').forEach((b) => b.addEventListener('click', close));
    const eEl = modal.querySelector('#eci-expected');
    this.bindMoneyInput(eEl);

    modal.querySelector('#form-edit-cmp-item')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const oldUnitName = item.unitName;
      const newUnitName = modal.querySelector('#eci-unit')?.value?.trim() || '';
      if (!newUnitName) {
        this.showToast('Tên đơn vị không được để trống.', 'error');
        return;
      }
      if (newUnitName !== oldUnitName) {
        const dup = campaign.items.some((x) => x !== item && x.unitName.trim().toLowerCase() === newUnitName.toLowerCase());
        if (dup) {
          this.showToast(`Đơn vị "${newUnitName}" đã tồn tại trong đợt thu này.`, 'error');
          return;
        }
        item.unitName = newUnitName;
        if (Array.isArray(campaign.members)) {
          campaign.members = campaign.members.map((m) => (m === oldUnitName ? newUnitName : m));
        }
        (this.fundData.fund_receipts || []).forEach((r) => {
          if (r.campaignId === campaign.id && r.memberName === oldUnitName) {
            r.memberName = newUnitName;
          }
        });
      }

      item.expectedAmount = this.parseFormattedNumber(eEl?.value);
      item.signer = modal.querySelector('#eci-signer')?.value?.trim() || '';
      item.voucherStatus = modal.querySelector('#eci-status')?.value || 'Đủ số liệu - Chưa ký';
      item.note = modal.querySelector('#eci-note')?.value?.trim() || '';
      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã cập nhật thông tin "${newUnitName}"!`, 'success');
    });
  }

  getUnitObligationRows(unitQuery = '', statusFilter = 'all') {
    const qNorm = this.removeAccents(unitQuery || '');
    const campaigns = this.getSortedCampaignEntries().map((e) => e.cmp);
    const receipts = this.fundData.fund_receipts || [];
    const rows = [];

    campaigns.forEach((cmp) => {
      const items = this.getCampaignItemsNormalized(cmp);
      const cmpReceipts = receipts.filter((r) => r.campaignId === cmp.id);
      items.forEach((it) => {
        if (qNorm && !this.removeAccents(it.unitName).includes(qNorm)) return;
        const unitRecs = cmpReceipts.filter((r) => r.memberName === it.unitName);
        const expected = Number(it.expectedAmount) || 0;
        const paid = unitRecs.reduce((s, r) => s + (Number(r.amount) || 0), 0);
        const remaining = Math.max(0, expected - paid);
        const status =
          expected <= 0 && paid <= 0
            ? 'Chưa có số liệu'
            : paid >= expected
              ? 'Đã nộp'
              : paid > 0
                ? 'Nộp thiếu'
                : 'Chưa nộp';
        const isPending = status === 'Chưa nộp' || status === 'Nộp thiếu' || status === 'Chưa có số liệu';
        if (statusFilter === 'pending' && !isPending) return;
        if (statusFilter === 'paid' && status !== 'Đã nộp') return;

        rows.push({
          campaignId: cmp.id,
          campaignName: cmp.name || '',
          projectName: cmp.projectName || '',
          dueDate: cmp.dueDate || '',
          unitName: it.unitName,
          expected,
          paid,
          remaining,
          status,
          isPending,
          paidDates: Array.from(new Set(unitRecs.map((r) => (r.paidDate ? this.formatDateVN(r.paidDate) : '')).filter(Boolean))).join(', '),
          receiptNos: unitRecs.map((r) => r.receiptNo).filter(Boolean).join(', '),
          note: it.note || '',
        });
      });
    });

    rows.sort((a, b) => {
      if (a.isPending !== b.isPending) return a.isPending ? -1 : 1;
      return String(b.dueDate || '').localeCompare(String(a.dueDate || ''));
    });
    return rows;
  }

  openUnitLookupModal(tabContainer) {
    document.getElementById('fin-unit-lookup-modal')?.remove();
    const allUnits = Array.from(
      new Set(
        (this.fundData.fund_campaigns || []).flatMap((cmp) =>
          this.getCampaignItemsNormalized(cmp).map((it) => it.unitName).filter(Boolean)
        )
      )
    ).sort((a, b) => a.localeCompare(b, 'vi'));

    let curQuery = '';
    let curStatus = 'all';

    const modal = document.createElement('div');
    modal.id = 'fin-unit-lookup-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 1020px; width: 95vw; max-height: 90vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-magnifying-glass-dollar" style="color: #7c3aed;"></i> Tra cứu Đóng góp & Công nợ theo Đơn vị</h3>
          <button type="button" class="btn-close-ulookup" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>

        <div style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); background: #f8fafc; display: flex; flex-wrap: wrap; gap: 8px; align-items: center;">
          <select id="ulookup-unit-select" class="form-control" style="width: 190px; flex: 0 0 190px; height: 34px; padding: 4px 8px; font-size: 0.8rem;">
            <option value="">-- Tất cả đơn vị (${allUnits.length}) --</option>
            ${allUnits.map((u) => `<option value="${this.escapeHtml(u)}">${this.escapeHtml(u)}</option>`).join('')}
          </select>
          <input type="text" id="ulookup-search" class="form-control" placeholder="Tìm tên đơn vị (không dấu: truong phat, tid...)" style="width: auto; flex: 1 1 220px; min-width: 180px; height: 34px; padding: 4px 10px; font-size: 0.8rem;">
          <select id="ulookup-status" class="form-control" style="width: 170px; flex: 0 0 170px; height: 34px; padding: 4px 8px; font-size: 0.8rem;">
            <option value="all">Tất cả trạng thái</option>
            <option value="pending">Chưa nộp & Nộp thiếu</option>
            <option value="paid">Đã nộp đủ</option>
          </select>
          <button type="button" id="btn-export-unit-lookup" class="button button-primary button-sm" style="height: 34px; background: #059669; border-color: #059669; white-space: nowrap;">
            <i class="fa-solid fa-file-excel"></i> Xuất Excel (.xlsx)
          </button>
        </div>

        <div id="ulookup-body" style="padding: 14px 18px; overflow-y: auto; flex: 1;"></div>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-ulookup').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    const renderBody = () => {
      const rows = this.getUnitObligationRows(curQuery, curStatus);
      const totExp = rows.reduce((s, r) => s + r.expected, 0);
      const totPaid = rows.reduce((s, r) => s + r.paid, 0);
      const totRem = rows.reduce((s, r) => s + r.remaining, 0);
      const paidCnt = rows.filter((r) => r.status === 'Đã nộp').length;
      const pendingCnt = rows.filter((r) => r.isPending).length;

      const bodyEl = modal.querySelector('#ulookup-body');
      bodyEl.innerHTML = `
        <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(170px, 1fr)); gap: 10px; margin-bottom: 12px;">
          <div style="background: var(--bg-card-subtle); padding: 10px 12px; border-radius: 8px; font-size: 0.78rem;">
            <div style="color: var(--text-muted);">Tổng khoản theo dõi</div>
            <strong style="font-size: 1rem;">${rows.length} khoản</strong>
            <div style="font-size: 0.72rem; color: var(--text-muted);">Đã nộp: ${paidCnt} | Chưa xong: ${pendingCnt}</div>
          </div>
          <div style="background: var(--bg-card-subtle); padding: 10px 12px; border-radius: 8px; font-size: 0.78rem;">
            <div style="color: var(--text-muted);">Tổng phải thu</div>
            <strong style="font-size: 1rem; color: var(--primary);">${this.formatMoney(totExp)}</strong>
          </div>
          <div style="background: var(--success-subtle); padding: 10px 12px; border-radius: 8px; font-size: 0.78rem;">
            <div style="color: var(--text-muted);">Đã nộp</div>
            <strong style="font-size: 1rem; color: var(--success);">${this.formatMoney(totPaid)}</strong>
          </div>
          <div style="background: var(--danger-subtle); padding: 10px 12px; border-radius: 8px; font-size: 0.78rem;">
            <div style="color: var(--text-muted);">Còn nợ</div>
            <strong style="font-size: 1rem; color: var(--danger);">${this.formatMoney(totRem)}</strong>
          </div>
        </div>

        <div class="finance-table-wrap" style="max-height: 52vh; overflow: auto;">
          <table class="finance-table">
            <thead style="position: sticky; top: 0; z-index: 2; background: var(--bg-card-subtle);">
              <tr>
                <th style="width: 44px; text-align: center;">STT</th>
                <th>Đơn vị</th>
                <th>Đợt thu phí / Quỹ</th>
                <th style="white-space: nowrap;">Hạn thu</th>
                <th style="text-align: right; white-space: nowrap;">Phải thu</th>
                <th style="text-align: right; white-space: nowrap;">Đã nộp</th>
                <th style="text-align: right; white-space: nowrap;">Còn nợ</th>
                <th style="text-align: center; white-space: nowrap;">Trạng thái</th>
                <th style="white-space: nowrap;">Ngày nộp / Phiếu</th>
                <th style="text-align: center; white-space: nowrap;">Mở</th>
              </tr>
            </thead>
            <tbody>
              ${rows.length === 0 ? `
                <tr><td colspan="10" style="text-align: center; padding: 24px; color: var(--text-muted);">Không tìm thấy khoản thu nào khớp điều kiện.</td></tr>
              ` : rows.map((r, idx) => {
                const stBadge = r.status === 'Đã nộp'
                  ? '<span class="fin-badge fin-badge-success">Đã nộp</span>'
                  : r.status === 'Nộp thiếu'
                    ? '<span class="fin-badge fin-badge-warning">Nộp thiếu</span>'
                    : r.status === 'Chưa nộp'
                      ? '<span class="fin-badge fin-badge-danger">Chưa nộp</span>'
                      : '<span class="fin-badge fin-badge-info">Chưa có số liệu</span>';
                return `
                  <tr>
                    <td style="text-align: center; color: var(--text-muted);">${idx + 1}</td>
                    <td><strong>${this.escapeHtml(r.unitName)}</strong></td>
                    <td style="max-width: 240px; white-space: normal;">${this.escapeHtml(r.campaignName)}</td>
                    <td style="white-space: nowrap;">${this.formatDateVN(r.dueDate)}</td>
                    <td style="text-align: right; font-weight: 600; white-space: nowrap;">${this.formatMoney(r.expected)}</td>
                    <td style="text-align: right; font-weight: 700; color: var(--success); white-space: nowrap;">${this.formatMoney(r.paid)}</td>
                    <td style="text-align: right; font-weight: 700; color: ${r.remaining > 0 ? 'var(--danger)' : 'var(--text-muted)'}; white-space: nowrap;">${this.formatMoney(r.remaining)}</td>
                    <td style="text-align: center; white-space: nowrap;">${stBadge}</td>
                    <td style="font-size: 0.74rem; color: var(--text-muted); white-space: nowrap;">${this.escapeHtml(r.paidDates || '—')}${r.receiptNos ? ` (${this.escapeHtml(r.receiptNos)})` : ''}</td>
                    <td style="text-align: center;">
                      <button type="button" class="button button-outline button-sm btn-goto-unit-cmp" data-cmp-id="${this.escapeHtml(r.campaignId)}" data-unit-name="${this.escapeHtml(r.unitName)}" style="padding: 4px 8px; font-size: 0.78rem; display: inline-flex; align-items: center; justify-content: center;" title="Mở đợt thu này &amp; chọn đơn vị ${this.escapeHtml(r.unitName)}" aria-label="Mở đợt thu này"><i class="fa-solid fa-arrow-up-right-from-square"></i></button>
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>
      `;

      bodyEl.querySelectorAll('.btn-goto-unit-cmp').forEach((btn) => {
        btn.addEventListener('click', () => {
          const cmpId = btn.getAttribute('data-cmp-id') || '';
          const unitName = btn.getAttribute('data-unit-name') || '';
          this.activeFundArea = 'campaigns';
          this.selectedCampaignId = cmpId;
          this.selectedCampaignUnitName = unitName;
          this.highlightedCampaignUnit = unitName;
          const entry = this.getSortedCampaignEntries().find((e) => e.cmp.id === cmpId);
          if (entry?.isDone) this.campaignsShowAll = true;
          close();
          if (tabContainer) {
            this.renderFundTab(tabContainer);
            requestAnimationFrame(() => {
              const activeCard = tabContainer.querySelector('.fund-campaign-card.active');
              activeCard?.scrollIntoView({ block: 'nearest', behavior: 'smooth' });
              if (unitName) {
                const targetRow = Array.from(tabContainer.querySelectorAll('.cmp-unit-row')).find(
                  (tr) => tr.getAttribute('data-unit-name') === unitName
                );
                if (targetRow) {
                  targetRow.scrollIntoView({ block: 'center', behavior: 'smooth' });
                  targetRow.style.transition = 'background-color 0.3s ease';
                  targetRow.style.backgroundColor = 'rgba(59, 130, 246, 0.18)';
                  targetRow.style.outline = '2px solid var(--primary)';
                  targetRow.style.outlineOffset = '-2px';
                  setTimeout(() => {
                    targetRow.style.outline = '';
                    targetRow.style.backgroundColor = 'rgba(59, 130, 246, 0.08)';
                  }, 2400);
                }
              }
              this.highlightedCampaignUnit = '';
            });
          }
        });
      });
    };

    const selUnit = modal.querySelector('#ulookup-unit-select');
    const inpSearch = modal.querySelector('#ulookup-search');
    const selStatus = modal.querySelector('#ulookup-status');

    selUnit?.addEventListener('change', () => {
      curQuery = selUnit.value || '';
      if (inpSearch) inpSearch.value = curQuery;
      renderBody();
    });
    inpSearch?.addEventListener('input', () => {
      curQuery = inpSearch.value || '';
      if (selUnit && selUnit.value !== curQuery) selUnit.value = '';
      renderBody();
    });
    selStatus?.addEventListener('change', () => {
      curStatus = selStatus.value || 'all';
      renderBody();
    });
    modal.querySelector('#btn-export-unit-lookup')?.addEventListener('click', () => {
      this.exportUnitObligationsToExcel(curQuery, curStatus);
    });

    renderBody();
  }

  async exportUnitObligationsToExcel(unitQuery = '', statusFilter = 'all') {
    if (!window.ExcelJS) {
      this.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const rows = this.getUnitObligationRows(unitQuery, statusFilter);
    if (rows.length === 0) {
      this.showToast('Không có dữ liệu đơn vị nào để xuất Excel.', 'warning');
      return;
    }

    const wb = new window.ExcelJS.Workbook();
    const ws = wb.addWorksheet('CongNo_DonVi');
    ws.columns = [
      { width: 6 },
      { width: 22 },
      { width: 34 },
      { width: 14 },
      { width: 18 },
      { width: 18 },
      { width: 18 },
      { width: 16 },
      { width: 24 },
      { width: 28 },
    ];

    const unitTitle = unitQuery ? unitQuery.toUpperCase() : 'TẤT CẢ ĐƠN VỊ';
    const stLabel = statusFilter === 'pending' ? 'Chưa nộp & Nộp thiếu' : statusFilter === 'paid' ? 'Đã nộp đủ' : 'Tất cả';
    this.styleExcelTitleBanner(
      ws,
      10,
      `BẢNG THEO DÕI THU PHÍ / CÔNG NỢ THEO ĐƠN VỊ: ${unitTitle}`,
      `Trạng thái lọc: [${stLabel}] | Số khoản: ${rows.length} | Ngày xuất: ${this.formatDateVN(todayIso())}`,
      'FFE0F2FE',
      'FF0C4A6E'
    );

    const hdr = ws.addRow([
      'STT',
      'Đơn vị thi công',
      'Đợt thu phí / Quỹ',
      'Hạn hoàn thành',
      'Phải thu (VNĐ)',
      'Đã nộp (VNĐ)',
      'Còn nợ (VNĐ)',
      'Trạng thái',
      'Ngày nộp / Số phiếu',
      'Ghi chú',
    ]);
    this.styleExcelHeaderRow(hdr, 'FF0284C7');
    ws.views = [{ state: 'frozen', ySplit: hdr.number }];
    ws.autoFilter = { from: { row: hdr.number, column: 1 }, to: { row: hdr.number, column: 10 } };

    let totExp = 0;
    let totPaid = 0;
    let totRem = 0;
    rows.forEach((r, idx) => {
      totExp += r.expected;
      totPaid += r.paid;
      totRem += r.remaining;
      const payMeta = r.paidDates ? `${r.paidDates}${r.receiptNos ? ` (${r.receiptNos})` : ''}` : '—';
      const row = ws.addRow([
        idx + 1,
        r.unitName,
        r.campaignName,
        this.formatDateVN(r.dueDate),
        r.expected,
        r.paid,
        r.remaining,
        r.status,
        payMeta,
        r.note,
      ]);
      row.height = 22;
      const zebraBg = idx % 2 === 1 ? 'FFF8FAFC' : 'FFFFFFFF';
      row.eachCell((cell, ci) => {
        cell.font = { name: 'Calibri', size: 10, color: { argb: 'FF1E293B' } };
        cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: zebraBg } };
        cell.alignment = {
          horizontal: [1, 4, 8].includes(ci) ? 'center' : [5, 6, 7].includes(ci) ? 'right' : 'left',
          vertical: 'middle',
          wrapText: true,
        };
        this.applyExcelBorder(cell);
      });
      [5, 6, 7].forEach((ci) => { row.getCell(ci).numFmt = '#,##0'; });
      const stCell = row.getCell(8);
      if (r.status === 'Đã nộp') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDCFCE7' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF166534' } };
      } else if (r.status === 'Nộp thiếu') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEF3C7' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF92400E' } };
      } else if (r.status === 'Chưa nộp') {
        stCell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFFEE2E2' } };
        stCell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF991B1B' } };
      }
      row.getCell(6).font = { name: 'Calibri', size: 10, bold: r.paid > 0, color: { argb: r.paid > 0 ? 'FF15803D' : 'FF64748B' } };
      row.getCell(7).font = { name: 'Calibri', size: 10, bold: r.remaining > 0, color: { argb: r.remaining > 0 ? 'FFB91C1C' : 'FF64748B' } };
    });

    const totRow = ws.addRow(['', `TỔNG CỘNG (${rows.length} khoản)`, '', '', totExp, totPaid, totRem, '', '', '']);
    totRow.height = 24;
    totRow.eachCell((cell, ci) => {
      cell.font = { name: 'Calibri', size: 10, bold: true, color: { argb: 'FF0F172A' } };
      cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
      cell.alignment = { horizontal: [5, 6, 7].includes(ci) ? 'right' : 'left', vertical: 'middle' };
      this.applyExcelBorder(cell, 'FF94A3B8', 'thin');
    });
    [5, 6, 7].forEach((ci) => { totRow.getCell(ci).numFmt = '#,##0'; });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    const safeUnit = unitQuery ? this.removeAccents(unitQuery).replace(/[^a-z0-9]+/gi, '_').slice(0, 24) : 'TatCa_DonVi';
    a.download = `CongNo_${safeUnit}_${todayIso()}.xlsx`;
    a.click();
    URL.revokeObjectURL(url);
    this.showToast(`Đã xuất thông tin thu của ${unitQuery || 'các đơn vị'} (${rows.length} khoản)!`, 'success');
  }

  async uploadAttachmentsToDriveFolder(files, folderSegments, prefix = 'TL') {
    if (!files || files.length === 0) return [];
    if (!gdrive || !gdrive.isSignedIn() || gdrive.currentUser?.isOffline) {
      throw new Error('Cần đăng nhập Google Drive để tải tệp tài liệu.');
    }
    const folderId = await gdrive.ensureFolderPath(folderSegments);
    const preloadedFiles = await gdrive.listProjectFiles(folderId);
    const safePrefix = String(prefix || 'TL').replace(/[^a-zA-Z0-9_-]/g, '') || 'TL';

    const uploaded = [];
    for (const file of files) {
      const safeFileName = `${safePrefix}_${Date.now()}_${file.name.replace(/[^\w.\-() ]+/g, '_')}`;
      const res = await gdrive.uploadBinaryFile(
        safeFileName,
        file,
        file.type || 'application/octet-stream',
        folderId,
        preloadedFiles
      );
      if (res && res.id) {
        uploaded.push({
          id: `ATT-${Date.now()}-${Math.random().toString(36).slice(2, 6)}`,
          name: file.name,
          mimeType: file.type || 'application/octet-stream',
          driveFileId: res.id,
          driveFolderPath: `MAIO_Data/${folderSegments.join('/')}`,
          webViewLink: res.webViewLink || `https://drive.google.com/file/d/${res.id}/view`,
          size: Number(file.size || res.size || 0),
          uploadedAt: new Date().toISOString(),
        });
      }
    }
    return uploaded;
  }

  async uploadLedgerAttachmentsToDrive(files, txMeta = {}) {
    const ym = String(txMeta.date || todayIso()).slice(0, 7) || todayIso().slice(0, 7);
    const folderSegments = ['03_QuanLy_ChiTieu', '02_QuyChung', 'ChungTu_ThuChi', ym];
    return this.uploadAttachmentsToDriveFolder(files, folderSegments, txMeta.voucherNo || 'CT');
  }

  getCampaignAttachmentsFolderSegments(campaign) {
    const rawName = String(campaign?.name || campaign?.id || 'DotThu')
      .normalize('NFD').replace(/[\u0300-\u036f]/g, '')
      .replace(/[đĐ]/g, 'd')
      .replace(/[^a-zA-Z0-9_-]+/g, '_')
      .replace(/^_+|_+$/g, '')
      .slice(0, 60) || 'DotThu';
    return ['03_QuanLy_ChiTieu', '02_QuyChung', 'TaiLieu_DotThu', rawName];
  }

  async uploadCampaignAttachmentsToDrive(files, campaign) {
    const folderSegments = this.getCampaignAttachmentsFolderSegments(campaign);
    return this.uploadAttachmentsToDriveFolder(files, folderSegments, 'TL');
  }

  openCampaignAttachmentsModal(campaign, tabContainer) {
    if (!campaign) return;
    if (!Array.isArray(campaign.attachments)) campaign.attachments = [];

    document.getElementById('fin-cmp-attachments-modal')?.remove();
    const folderPath = `MAIO_Data/${this.getCampaignAttachmentsFolderSegments(campaign).join('/')}`;

    const modal = document.createElement('div');
    modal.id = 'fin-cmp-attachments-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 94vw; max-height: 88vh; display: flex; flex-direction: column;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 12px;">
          <div>
            <h3 style="margin: 0; font-size: 1rem;"><i class="fa-solid fa-paperclip" style="color: #7c3aed;"></i> Tài liệu đính kèm đợt thu</h3>
            <div style="font-size: 0.78rem; color: var(--text-muted); margin-top: 2px;">${this.escapeHtml(campaign.name || '')}</div>
          </div>
          <button type="button" class="btn-close-modal" style="background: none; border: none; font-size: 1.4rem; cursor: pointer;">&times;</button>
        </div>

        <div class="modal-body" style="padding: 14px 18px; overflow-y: auto; display: flex; flex-direction: column; gap: 12px;">
          <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 10px; background: var(--bg-card-subtle); padding: 10px 12px; border-radius: 8px; border: 1px solid var(--border-color);">
            <div style="font-size: 0.76rem; color: var(--text-muted); line-height: 1.4;">
              <div><i class="fa-brands fa-google-drive" style="color: #2563eb;"></i> Tự động đồng bộ vào Drive:</div>
              <code style="font-size: 0.72rem; color: var(--text-main); word-break: break-all;">${this.escapeHtml(folderPath)}</code>
            </div>
            <div>
              <input type="file" id="inp-cmp-add-att" multiple accept="image/*,.pdf,.doc,.docx,.xls,.xlsx,.ppt,.pptx,.txt,.zip" style="display: none;">
              <button type="button" id="btn-cmp-add-att" class="button button-primary button-sm" style="background: #7c3aed; border-color: #7c3aed;">
                <i class="fa-solid fa-plus"></i> Thêm tài liệu
              </button>
            </div>
          </div>

          <div id="cmp-att-upload-status" style="display: none; font-size: 0.8rem; color: #2563eb; background: #eff6ff; padding: 8px 12px; border-radius: 8px; border: 1px solid #bfdbfe;"></div>
          <div id="cmp-att-list" style="display: grid; grid-template-columns: repeat(auto-fill, minmax(195px, 1fr)); gap: 10px;"></div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end;">
          <button type="button" class="button button-outline btn-close-modal">Đóng</button>
        </div>
      </div>
    `;

    document.body.appendChild(modal);

    const listEl = modal.querySelector('#cmp-att-list');
    const statusEl = modal.querySelector('#cmp-att-upload-status');
    const fileInput = modal.querySelector('#inp-cmp-add-att');
    const addBtn = modal.querySelector('#btn-cmp-add-att');

    const updateHeaderBadge = () => {
      const btn = tabContainer?.querySelector('#btn-cmp-attachments');
      if (btn) {
        btn.innerHTML = `<i class="fa-solid fa-paperclip"></i> Tài liệu (${(campaign.attachments || []).length})`;
      }
    };

    const getFileIcon = (name) => {
      const lower = String(name || '').toLowerCase();
      if (lower.endsWith('.pdf')) return 'fa-file-pdf text-danger';
      if (/\.(xlsx?|csv)$/i.test(lower)) return 'fa-file-excel text-success';
      if (/\.(docx?)$/i.test(lower)) return 'fa-file-word text-primary';
      return 'fa-file';
    };

    const renderList = () => {
      const atts = Array.isArray(campaign.attachments) ? campaign.attachments : [];
      if (atts.length === 0) {
        listEl.style.display = 'block';
        listEl.innerHTML = `
          <div style="padding: 28px 16px; text-align: center; border: 1px dashed var(--border-color); border-radius: 10px; color: var(--text-muted); font-size: 0.82rem;">
            Chưa có tài liệu đính kèm cho đợt thu này.<br>
            Bấm <strong>+ Thêm tài liệu</strong> để tải ảnh, bảng phân bổ, thông báo hoặc chứng từ lên Google Drive.
          </div>
        `;
        updateHeaderBadge();
        return;
      }

      listEl.style.display = 'grid';
      listEl.innerHTML = atts.map((att) => {
        const isImg = String(att.mimeType || '').startsWith('image/') || /\.(png|jpe?g|gif|webp|bmp)$/i.test(att.name || '');
        const kb = att.size ? `${Math.max(1, Math.round(att.size / 1024))} KB` : '';
        const dateStr = att.uploadedAt ? this.formatDateVN(att.uploadedAt.slice(0, 10)) : '';
        return `
          <div style="border: 1px solid var(--border-color); border-radius: 10px; background: var(--bg-card); padding: 8px; display: flex; flex-direction: column; gap: 6px;">
            ${isImg ? `
              <div style="height: 112px; background: #f1f5f9; border-radius: 6px; display: flex; align-items: center; justify-content: center; overflow: hidden;">
                <span data-att-loading="${att.id}" style="font-size: 0.72rem; color: var(--text-muted);">Đang tải ảnh...</span>
                <img data-att-img="${att.id}" src="" alt="${this.escapeHtml(att.name)}" style="display: none; width: 100%; height: 100%; object-fit: cover; cursor: zoom-in;">
              </div>
            ` : `
              <div style="height: 112px; background: #f8fafc; border-radius: 6px; display: flex; flex-direction: column; align-items: center; justify-content: center; gap: 6px; color: #475569;">
                <i class="fa-regular ${getFileIcon(att.name)}" style="font-size: 2rem;"></i>
                <span style="font-size: 0.7rem; color: var(--text-muted);">${kb || 'Tài liệu'}</span>
              </div>
            `}
            <div style="font-size: 0.78rem; font-weight: 600; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;" title="${this.escapeHtml(att.name || '')}">
              ${this.escapeHtml(att.name || 'Tài liệu')}
            </div>
            <div style="font-size: 0.7rem; color: var(--text-muted);">
              ${[dateStr, kb].filter(Boolean).join(' • ') || 'Đã lưu trên Drive'}
            </div>
            <div style="display: flex; gap: 4px; align-items: center; margin-top: auto;">
              <a href="${this.escapeHtml(att.webViewLink || '#')}" target="_blank" rel="noopener noreferrer" class="button button-outline button-sm" style="flex: 1; text-align: center; font-size: 0.72rem; padding: 4px 6px;">
                <i class="fa-solid fa-up-right-from-square"></i> Drive
              </a>
              <button type="button" class="button button-outline button-sm btn-dl-cmp-att" data-att-id="${att.id}" style="font-size: 0.72rem; padding: 4px 8px;" title="Tải về máy">
                <i class="fa-solid fa-download"></i>
              </button>
              <button type="button" class="button button-outline button-sm btn-del-cmp-att" data-att-id="${att.id}" style="color: var(--danger); border-color: #fecaca; font-size: 0.72rem; padding: 4px 8px;" title="Gỡ tài liệu khỏi đợt thu">
                <i class="fa-solid fa-trash"></i>
              </button>
            </div>
          </div>
        `;
      }).join('');

      this.hydrateAttachmentPreviews(listEl, atts);

      listEl.querySelectorAll('.btn-dl-cmp-att').forEach((btn) => {
        btn.addEventListener('click', async () => {
          const attId = btn.getAttribute('data-att-id');
          const att = atts.find((a) => a.id === attId);
          if (!att?.driveFileId) return;
          try {
            const url = await this.resolveDriveBlobUrl(att.driveFileId);
            if (url) {
              const a = document.createElement('a');
              a.href = url;
              a.download = att.name || 'tai-lieu';
              document.body.appendChild(a);
              a.click();
              a.remove();
            }
          } catch (err) {
            alert(`Không tải được tệp: ${err.message}`);
          }
        });
      });

      listEl.querySelectorAll('.btn-del-cmp-att').forEach((btn) => {
        btn.addEventListener('click', () => {
          const attId = btn.getAttribute('data-att-id');
          const att = atts.find((a) => a.id === attId);
          if (!att) return;
          if (!confirm(`Gỡ tài liệu "${att.name}" khỏi đợt thu này?`)) return;
          campaign.attachments = campaign.attachments.filter((a) => a.id !== attId);
          this.saveFundLocal();
          renderList();
        });
      });

      updateHeaderBadge();
    };

    addBtn?.addEventListener('click', () => fileInput?.click());
    fileInput?.addEventListener('change', async (e) => {
      const files = Array.from(e.target.files || []);
      fileInput.value = '';
      if (files.length === 0) return;

      addBtn.disabled = true;
      statusEl.style.display = 'block';
      statusEl.textContent = `Đang tải ${files.length} tài liệu lên Google Drive và đồng bộ...`;
      try {
        const uploaded = await this.uploadCampaignAttachmentsToDrive(files, campaign);
        campaign.attachments = [...(campaign.attachments || []), ...uploaded];
        this.saveFundLocal();
        statusEl.textContent = `Đã tải lên và đồng bộ ${uploaded.length} tài liệu thành công.`;
        renderList();
        setTimeout(() => {
          if (statusEl) statusEl.style.display = 'none';
        }, 3000);
      } catch (err) {
        statusEl.style.display = 'none';
        alert(`Lỗi tải tài liệu lên Drive: ${err.message}`);
      } finally {
        addBtn.disabled = false;
      }
    });

    const closeModal = () => {
      modal.remove();
      this.renderFundTab(tabContainer);
    };
    modal.querySelectorAll('.btn-close-modal').forEach((btn) => btn.addEventListener('click', closeModal));
    modal.addEventListener('click', (e) => {
      if (e.target === modal) closeModal();
    });

    renderList();
  }

  async resolveDriveBlobUrl(fileId) {
    if (!fileId) return '';
    if (this._driveBlobCache.has(fileId)) {
      return this._driveBlobCache.get(fileId);
    }
    if (!gdrive || !gdrive.isSignedIn()) return '';
    const blob = await gdrive.downloadBlobFile(fileId);
    const url = URL.createObjectURL(blob);
    this._driveBlobCache.set(fileId, url);
    return url;
  }

  openAttachmentLightbox(url, title = 'Chứng từ') {
    document.getElementById('fin-att-lightbox')?.remove();
    const lb = document.createElement('div');
    lb.id = 'fin-att-lightbox';
    lb.className = 'modal-overlay';
    lb.style.zIndex = '10050';
    lb.innerHTML = `
      <div class="modal-container" style="max-width: 92vw; max-height: 92vh; width: auto; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 10px 16px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 12px;">
          <strong style="font-size: 0.9rem;">${this.escapeHtml(title)}</strong>
          <button type="button" class="btn-close-lb" style="background: none; border: none; font-size: 1.4rem; cursor: pointer;">&times;</button>
        </div>
        <div style="padding: 12px; background: #0f172a; display: flex; align-items: center; justify-content: center; overflow: auto;">
          <img src="${url}" alt="${this.escapeHtml(title)}" style="max-width: 86vw; max-height: 80vh; object-fit: contain; border-radius: 6px;">
        </div>
      </div>
    `;
    document.body.appendChild(lb);
    const close = () => lb.remove();
    lb.querySelector('.btn-close-lb')?.addEventListener('click', close);
    lb.addEventListener('click', (e) => { if (e.target === lb) close(); });
  }

  hydrateAttachmentPreviews(containerEl, attachments = []) {
    attachments.forEach(async (att) => {
      if (!att?.driveFileId) return;
      const imgEl = containerEl.querySelector(`[data-att-img="${att.id}"]`);
      if (!imgEl) return;
      try {
        const url = await this.resolveDriveBlobUrl(att.driveFileId);
        if (url) {
          imgEl.src = url;
          imgEl.style.display = 'block';
          const statusEl = containerEl.querySelector(`[data-att-loading="${att.id}"]`);
          if (statusEl) statusEl.style.display = 'none';
          imgEl.onclick = () => this.openAttachmentLightbox(url, att.name || 'Chứng từ');
        }
      } catch (err) {
        const statusEl = containerEl.querySelector(`[data-att-loading="${att.id}"]`);
        if (statusEl) statusEl.textContent = 'Không tải được ảnh';
      }
    });
  }

  renderLedgerSelectedPreview(panelEl, tx, accMap, tabContainer) {
    if (!tx) {
      panelEl.innerHTML = `
        <div style="padding: 10px 12px; border: 1px dashed var(--border-color); border-radius: 8px; font-size: 0.78rem; color: var(--text-muted); text-align: center;">
          Click vào một dòng trong Sổ Nhật ký để xem tài liệu / hình ảnh chứng từ đính kèm (hoặc nhấp đúp để xem chi tiết & sửa/xóa).
        </div>
      `;
      return;
    }

    const atts = Array.isArray(tx.attachments) ? tx.attachments : [];
    const accName = accMap.get(tx.accountId)?.name || tx.accountId;

    panelEl.innerHTML = `
      <div style="border: 1px solid var(--border-color); border-radius: 10px; padding: 10px 12px; background: var(--bg-card-subtle);">
        <div style="display: flex; justify-content: space-between; align-items: center; flex-wrap: wrap; gap: 8px; margin-bottom: ${atts.length > 0 ? '10px' : '0'};">
          <div style="font-size: 0.8rem;">
            <strong>${this.escapeHtml(tx.voucherNo || '')}</strong> • ${this.formatDateVN(tx.date)} • <strong>${this.escapeHtml(tx.content)}</strong>
            <span style="color: var(--text-muted);">(${this.escapeHtml(accName)})</span>
          </div>
          <div style="display: flex; gap: 6px; align-items: center;">
            ${tx.type === 'Thu' ? `<button type="button" id="btn-prev-print-rec" class="button button-outline button-sm" style="color: #0284c7; border-color: #7dd3fc;"><i class="fa-solid fa-print"></i> In Phiếu Thu</button>` : ''}
            <button type="button" id="btn-prev-detail-tx" class="button button-outline button-sm"><i class="fa-solid fa-eye"></i> Chi tiết / Sửa</button>
          </div>
        </div>
        ${atts.length === 0 ? `
          <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 6px;">Chưa có hình ảnh chứng từ đính kèm cho giao dịch này. Bấm <strong>Chi tiết / Sửa</strong> để tải thêm ảnh lên Drive.</div>
        ` : `
          <div style="display: flex; flex-wrap: wrap; gap: 10px;">
            ${atts.map((att) => {
              const isImg = String(att.mimeType || '').startsWith('image/') || /\.(png|jpe?g|gif|webp|bmp)$/i.test(att.name || '');
              return `
                <div style="border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); padding: 6px; width: 148px; display: flex; flex-direction: column; gap: 4px;">
                  ${isImg ? `
                    <div style="height: 92px; background: #f1f5f9; border-radius: 6px; display: flex; align-items: center; justify-content: center; overflow: hidden;">
                      <span data-att-loading="${att.id}" style="font-size: 0.72rem; color: var(--text-muted);">Đang tải ảnh...</span>
                      <img data-att-img="${att.id}" src="" alt="${this.escapeHtml(att.name)}" style="display: none; width: 100%; height: 100%; object-fit: cover; cursor: zoom-in;">
                    </div>
                  ` : `
                    <a href="${this.escapeHtml(att.webViewLink || '#')}" target="_blank" rel="noopener" style="height: 92px; background: #eff6ff; border-radius: 6px; display: flex; flex-direction: column; align-items: center; justify-content: center; color: #1d4ed8; text-decoration: none; gap: 4px;">
                      <i class="fa-solid fa-file-pdf" style="font-size: 1.6rem;"></i>
                      <span style="font-size: 0.7rem;">Mở trên Drive</span>
                    </a>
                  `}
                  <div style="font-size: 0.72rem; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${this.escapeHtml(att.name)}">${this.escapeHtml(att.name)}</div>
                </div>
              `;
            }).join('')}
          </div>
        `}
      </div>
    `;

    panelEl.querySelector('#btn-prev-print-rec')?.addEventListener('click', () => this.openLedgerReceiptModal(tx, accMap, tabContainer));
    panelEl.querySelector('#btn-prev-detail-tx')?.addEventListener('click', () => this.openFundLedgerDetailModal(tx.id, tabContainer));
    this.hydrateAttachmentPreviews(panelEl, atts);
  }

  openLedgerReceiptModal(tx, accMap, tabContainer) {
    if (!tx) return;
    const linkedReceipt = (this.fundData.fund_receipts || []).find((r) => r.ledgerId === tx.id || r.id === tx.receiptId);
    if (linkedReceipt) {
      const cmp = (this.fundData.fund_campaigns || []).find((c) => c.id === linkedReceipt.campaignId) || null;
      this.openReceiptPreviewModal(linkedReceipt, cmp, tabContainer);
      return;
    }

    const accName = accMap?.get(tx.accountId)?.name || 'Chuyển khoản / Tiền mặt';
    const syntheticReceipt = {
      id: `REC-LED-${tx.id}`,
      receiptNo: tx.voucherNo || `PT-${String(tx.id).slice(-4)}`,
      campaignId: '',
      memberName: tx.content || tx.party || 'Người nộp tiền',
      payerDisplayName: tx.content || tx.party || 'Người nộp tiền',
      customReason: `${tx.category || 'Thu quỹ'}${tx.party ? ` (${tx.party})` : ''}`,
      amount: Number(tx.amount) || 0,
      paidDate: tx.date || todayIso(),
      method: accName,
      note: tx.note || '',
      _ledgerTxRef: tx,
    };
    this.openReceiptPreviewModal(syntheticReceipt, { name: tx.category || 'Thu quỹ' }, tabContainer);
  }

  deleteFundLedgerTx(txId, tabContainer) {
    const tx = (this.fundData.fund_ledger || []).find((x) => x.id === txId);
    if (!tx) return;
    if (!confirm(`Xóa giao dịch "${tx.content || tx.voucherNo}" (${this.formatMoney(tx.amount)}) khỏi Sổ Nhật ký?`)) return;
    this.fundData.fund_ledger = this.fundData.fund_ledger.filter((x) => x.id !== txId);
    if (this.selectedLedgerTxId === txId) this.selectedLedgerTxId = '';
    this.saveFundLocal();
    this.renderFundTab(tabContainer);
    this.showToast('Đã xóa giao dịch khỏi Sổ Nhật ký.', 'info');
  }

  openFundLedgerDetailModal(txId, tabContainer) {
    const tx = (this.fundData.fund_ledger || []).find((t) => t.id === txId);
    if (!tx) return;
    document.getElementById('fin-detail-ledger-modal')?.remove();

    const accounts = this.fundData.fund_accounts || [];
    const accMap = new Map(accounts.map((a) => [a.id, a]));
    const accName = accMap.get(tx.accountId)?.name || tx.accountId;
    const toAccName = tx.toAccountId ? (accMap.get(tx.toAccountId)?.name || tx.toAccountId) : '';
    const atts = Array.isArray(tx.attachments) ? tx.attachments : [];

    const modal = document.createElement('div');
    modal.id = 'fin-detail-ledger-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10050';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 680px; width: 94vw; max-height: 90vh; display: flex; flex-direction: column; overflow: hidden;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-file-invoice-dollar" style="color: var(--primary);"></i> Chi tiết Giao dịch (${this.escapeHtml(tx.voucherNo || tx.id)})</h3>
          <button type="button" class="btn-close-dfl" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <div style="padding: 16px 18px; overflow-y: auto; flex: 1; display: flex; flex-direction: column; gap: 14px;">
          <div style="display: grid; grid-template-columns: repeat(auto-fit, minmax(190px, 1fr)); gap: 10px; background: var(--bg-card-subtle); padding: 12px 14px; border-radius: 10px; font-size: 0.84rem;">
            <div><span style="color: var(--text-muted);">Loại giao dịch:</span><br><strong>${this.escapeHtml(tx.type)}</strong></div>
            <div><span style="color: var(--text-muted);">Ngày giao dịch:</span><br><strong>${this.formatDateVN(tx.date)}</strong></div>
            <div><span style="color: var(--text-muted);">Số tiền:</span><br><strong style="font-size: 1rem; color: ${tx.type === 'Thu' ? 'var(--success)' : tx.type === 'Chi' ? 'var(--danger)' : 'var(--primary)'};">${this.formatMoney(tx.amount)}</strong></div>
            <div><span style="color: var(--text-muted);">Quỹ / Tài khoản:</span><br><strong>${this.escapeHtml(toAccName ? `${accName} → ${toAccName}` : accName)}</strong></div>
            <div><span style="color: var(--text-muted);">Danh mục:</span><br><strong>${this.escapeHtml(tx.category || '—')}</strong></div>
            <div><span style="color: var(--text-muted);">Đối tượng / Người nhận:</span><br><strong>${this.escapeHtml(tx.party || '—')}</strong></div>
            <div style="grid-column: 1 / -1;"><span style="color: var(--text-muted);">Nội dung diễn giải:</span><br><strong>${this.escapeHtml(tx.content || '—')}</strong></div>
            ${tx.note ? `<div style="grid-column: 1 / -1;"><span style="color: var(--text-muted);">Ghi chú:</span> ${this.escapeHtml(tx.note)}</div>` : ''}
          </div>

          <div>
            <div style="font-weight: 700; font-size: 0.86rem; margin-bottom: 8px;"><i class="fa-solid fa-paperclip" style="color: var(--primary);"></i> Chứng từ / Hình ảnh đính kèm (${atts.length})</div>
            ${atts.length === 0 ? `
              <div style="padding: 14px; border: 1px dashed var(--border-color); border-radius: 8px; text-align: center; font-size: 0.8rem; color: var(--text-muted);">Chưa có tài liệu hình ảnh đính kèm. Bấm <strong>Chỉnh sửa</strong> để tải lên.</div>
            ` : `
              <div style="display: grid; grid-template-columns: repeat(auto-fill, minmax(160px, 1fr)); gap: 10px;">
                ${atts.map((att) => {
                  const isImg = String(att.mimeType || '').startsWith('image/') || /\.(png|jpe?g|gif|webp|bmp)$/i.test(att.name || '');
                  return `
                    <div style="border: 1px solid var(--border-color); border-radius: 8px; padding: 6px; background: var(--bg-card); display: flex; flex-direction: column; gap: 5px;">
                      ${isImg ? `
                        <div style="height: 120px; background: #f1f5f9; border-radius: 6px; display: flex; align-items: center; justify-content: center; overflow: hidden;">
                          <span data-att-loading="${att.id}" style="font-size: 0.74rem; color: var(--text-muted);">Đang tải ảnh...</span>
                          <img data-att-img="${att.id}" src="" alt="${this.escapeHtml(att.name)}" style="display: none; width: 100%; height: 100%; object-fit: cover; cursor: zoom-in;">
                        </div>
                      ` : `
                        <a href="${this.escapeHtml(att.webViewLink || '#')}" target="_blank" rel="noopener" style="height: 120px; background: #eff6ff; border-radius: 6px; display: flex; flex-direction: column; align-items: center; justify-content: center; color: #1d4ed8; text-decoration: none; gap: 4px;">
                          <i class="fa-solid fa-file-pdf" style="font-size: 1.8rem;"></i>
                          <span style="font-size: 0.72rem;">Mở trên Drive</span>
                        </a>
                      `}
                      <div style="font-size: 0.74rem; font-weight: 600; overflow: hidden; text-overflow: ellipsis; white-space: nowrap;" title="${this.escapeHtml(att.name)}">${this.escapeHtml(att.name)}</div>
                    </div>
                  `;
                }).join('')}
              </div>
            `}
          </div>
        </div>
        <div style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 8px; flex-wrap: wrap;">
          <button type="button" id="btn-dfl-delete" class="button button-outline" style="color: var(--danger); border-color: #fecaca;">
            <i class="fa-solid fa-trash"></i> Xóa giao dịch
          </button>
          <div style="display: flex; gap: 8px; flex-wrap: wrap;">
            <button type="button" class="button button-outline btn-close-dfl">Đóng</button>
            ${tx.type === 'Thu' ? `<button type="button" id="btn-dfl-print" class="button button-outline" style="color: #0284c7; border-color: #7dd3fc;"><i class="fa-solid fa-print"></i> In Phiếu Thu</button>` : ''}
            <button type="button" id="btn-dfl-edit" class="button button-primary"><i class="fa-solid fa-pen"></i> Chỉnh sửa</button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-dfl').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    modal.querySelector('#btn-dfl-print')?.addEventListener('click', () => {
      close();
      this.openLedgerReceiptModal(tx, accMap, tabContainer);
    });
    modal.querySelector('#btn-dfl-edit')?.addEventListener('click', () => {
      close();
      this.openEditFundLedgerModal(tx.id, tabContainer);
    });
    modal.querySelector('#btn-dfl-delete')?.addEventListener('click', () => {
      close();
      this.deleteFundLedgerTx(tx.id, tabContainer);
    });

    this.hydrateAttachmentPreviews(modal, atts);
  }

  openEditFundLedgerModal(txId, tabContainer) {
    const tx = (this.fundData.fund_ledger || []).find((t) => t.id === txId);
    if (!tx) return;
    document.getElementById('fin-edit-ledger-modal')?.remove();

    const accounts = this.fundData.fund_accounts || [];
    const curCat = String(tx.category || '').trim();
    const catList = Array.from(
      new Set([
        ...(tx.type === 'Thu' ? FUND_INCOME_CATEGORIES : tx.type === 'Chi' ? FUND_EXPENSE_CATEGORIES : ['Chuyển quỹ nội bộ']),
        ...FUND_INCOME_CATEGORIES,
        ...FUND_EXPENSE_CATEGORIES,
        'Chuyển quỹ nội bộ',
        ...(curCat ? [curCat] : []),
      ])
    );

    const modal = document.createElement('div');
    modal.id = 'fin-edit-ledger-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '10050';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-pen-to-square" style="color: var(--primary);"></i> Sửa giao dịch Sổ Quỹ (${this.escapeHtml(tx.voucherNo || tx.id)})</h3>
          <button type="button" class="btn-close-efl" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-edit-fund-ledger" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group">
              <label>Loại giao dịch *</label>
              <select id="efl-type" class="form-control">
                <option value="Thu" ${tx.type === 'Thu' ? 'selected' : ''}>Thu quỹ</option>
                <option value="Chi" ${tx.type === 'Chi' ? 'selected' : ''}>Chi quỹ</option>
                <option value="Chuyển quỹ" ${tx.type === 'Chuyển quỹ' ? 'selected' : ''}>Chuyển quỹ</option>
              </select>
            </div>
            <div class="finance-form-group">
              <label>Ngày giao dịch *</label>
              <input type="date" id="efl-date" class="form-control" value="${this.escapeHtml(tx.date || todayIso())}" required>
            </div>
            <div class="finance-form-group">
              <label>Số tiền (VNĐ) *</label>
              <input type="text" id="efl-amount" class="form-control" value="${this.formatMoney(tx.amount).replace(/\s*đ$/, '')}" required>
            </div>
            <div class="finance-form-group">
              <label>Tài khoản / Quỹ nguồn *</label>
              <select id="efl-account" class="form-control">
                ${accounts.map((a) => `<option value="${a.id}" ${a.id === tx.accountId ? 'selected' : ''}>${this.escapeHtml(a.name)}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full" id="efl-to-acc-wrap" style="display: ${tx.type === 'Chuyển quỹ' ? 'block' : 'none'};">
              <label>Tài khoản nhận *</label>
              <select id="efl-to-account" class="form-control">
                ${accounts.map((a) => `<option value="${a.id}" ${a.id === tx.toAccountId ? 'selected' : ''}>${this.escapeHtml(a.name)}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full" id="efl-cmp-wrap" style="display: ${tx.type === 'Chuyển quỹ' ? 'none' : 'block'};">
              <label>Thuộc Đợt thu quỹ / Nhóm quỹ</label>
              <select id="efl-campaign" class="form-control">
                <option value="">— Quỹ chung (Không gắn đợt riêng) —</option>
                ${(this.fundData.fund_campaigns || []).map((c) => `<option value="${this.escapeHtml(c.id)}" ${c.id === tx.campaignId ? 'selected' : ''}>${this.escapeHtml(c.name)}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Danh mục chuẩn</label>
              <input type="text" id="efl-cat" list="efl-cat-list" class="form-control" value="${this.escapeHtml(curCat)}" placeholder="Chọn hoặc nhập danh mục...">
              <datalist id="efl-cat-list">
                ${catList.map((c) => `<option value="${this.escapeHtml(c)}"></option>`).join('')}
              </datalist>
            </div>
            <div class="finance-form-group full">
              <label>Nội dung diễn giải *</label>
              <input type="text" id="efl-content" class="form-control" value="${this.escapeHtml(tx.content || '')}" required>
            </div>
            <div class="finance-form-group">
              <label>Đối tượng / Người nhận</label>
              <input type="text" id="efl-party" class="form-control" value="${this.escapeHtml(tx.party || '')}">
            </div>
            <div class="finance-form-group">
              <label>Ghi chú</label>
              <input type="text" id="efl-note" class="form-control" value="${this.escapeHtml(tx.note || '')}">
            </div>
            <div class="finance-form-group full">
              <label>Chứng từ / Hình ảnh đính kèm (Drive)</label>
              <div id="efl-existing-atts" style="display: flex; flex-wrap: wrap; gap: 6px; margin-bottom: 6px;"></div>
              <input type="file" id="efl-add-atts" class="form-control" accept="image/*,.pdf" multiple style="padding: 5px 8px; height: auto; font-size: 0.78rem;">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-efl">Hủy</button>
            <button type="submit" id="btn-efl-save" class="button button-primary"><i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-efl').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });
    this.bindMoneyInput(modal.querySelector('#efl-amount'));
    this.bindTransferAccountSwap(modal.querySelector('#efl-account'), modal.querySelector('#efl-to-account'));

    let draftAttachments = Array.isArray(tx.attachments) ? [...tx.attachments] : [];
    const renderExistingAtts = () => {
      const box = modal.querySelector('#efl-existing-atts');
      if (!box) return;
      if (draftAttachments.length === 0) {
        box.innerHTML = '<span style="font-size: 0.74rem; color: var(--text-muted);">Chưa có tệp đính kèm.</span>';
        return;
      }
      box.innerHTML = draftAttachments.map((att, idx) => `
        <span class="fin-badge fin-badge-info" style="gap: 6px; padding: 3px 8px;">
          <i class="fa-solid fa-paperclip"></i>
          <span style="max-width: 160px; overflow: hidden; text-overflow: ellipsis;">${this.escapeHtml(att.name)}</span>
          <button type="button" class="btn-rm-efl-att" data-idx="${idx}" style="background: none; border: none; color: #dc2626; cursor: pointer; font-weight: 700; padding: 0;">&times;</button>
        </span>
      `).join('');
      box.querySelectorAll('.btn-rm-efl-att').forEach((b) => {
        b.addEventListener('click', () => {
          const i = Number(b.getAttribute('data-idx'));
          draftAttachments.splice(i, 1);
          renderExistingAtts();
        });
      });
    };
    renderExistingAtts();

    const typeSel = modal.querySelector('#efl-type');
    const toAccWrap = modal.querySelector('#efl-to-acc-wrap');
    const cmpWrap = modal.querySelector('#efl-cmp-wrap');
    typeSel?.addEventListener('change', () => {
      if (toAccWrap) toAccWrap.style.display = typeSel.value === 'Chuyển quỹ' ? 'block' : 'none';
      if (cmpWrap) cmpWrap.style.display = typeSel.value === 'Chuyển quỹ' ? 'none' : 'block';
    });

    modal.querySelector('#form-edit-fund-ledger')?.addEventListener('submit', async (e) => {
      e.preventDefault();
      const type = modal.querySelector('#efl-type')?.value || tx.type;
      const date = modal.querySelector('#efl-date')?.value || tx.date;
      const amount = this.parseFormattedNumber(modal.querySelector('#efl-amount')?.value);
      const accountId = modal.querySelector('#efl-account')?.value || tx.accountId;
      const toAccountId = type === 'Chuyển quỹ' ? (modal.querySelector('#efl-to-account')?.value || '') : '';
      const category = modal.querySelector('#efl-cat')?.value?.trim() || tx.category || '';
      const content = modal.querySelector('#efl-content')?.value?.trim() || '';
      const party = modal.querySelector('#efl-party')?.value?.trim() || '';
      const note = modal.querySelector('#efl-note')?.value?.trim() || '';
      const newFiles = Array.from(modal.querySelector('#efl-add-atts')?.files || []);

      if (amount <= 0 || !content) {
        this.showToast('Vui lòng nhập đầy đủ Số tiền (> 0) và Nội dung.', 'error');
        return;
      }
      if (type === 'Chuyển quỹ' && accountId === toAccountId) {
        this.showToast('Tài khoản chuyển và nhận không được trùng nhau.', 'error');
        return;
      }

      if (newFiles.length > 0) {
        const saveBtn = modal.querySelector('#btn-efl-save');
        if (saveBtn) {
          saveBtn.disabled = true;
          saveBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang tải ảnh lên Drive...';
        }
        try {
          const uploaded = await this.uploadLedgerAttachmentsToDrive(newFiles, { voucherNo: tx.voucherNo || 'CT', date });
          draftAttachments = [...draftAttachments, ...uploaded];
        } catch (err) {
          this.showToast(`Lỗi tải ảnh chứng từ lên Drive: ${err.message || err}`, 'error');
          if (saveBtn) {
            saveBtn.disabled = false;
            saveBtn.innerHTML = '<i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi';
          }
          return;
        }
      }

      tx.type = type;
      tx.date = date;
      tx.amount = amount;
      tx.accountId = accountId;
      tx.toAccountId = toAccountId;
      tx.campaignId = type === 'Chuyển quỹ' ? '' : (modal.querySelector('#efl-campaign')?.value || '');
      tx.category = category;
      tx.content = content;
      tx.party = party;
      tx.note = note;
      tx.attachments = draftAttachments;

      // Đồng bộ nếu giao dịch này được tạo tự động từ một phiếu thu
      if (String(tx.id || '').startsWith('FL-REC-')) {
        (this.fundData.fund_receipts || []).forEach((r) => {
          if (r.ledgerId === tx.id) {
            r.amount = amount;
            r.paidDate = date;
          }
        });
      }

      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(`Đã cập nhật giao dịch ${tx.voucherNo || ''}!`, 'success');
    });
  }

  openFundSettingsModal(tabContainer) {
    document.getElementById('fin-fund-settings-modal')?.remove();
    const s = this.getFundSettings();
    const modal = document.createElement('div');
    modal.id = 'fin-fund-settings-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 520px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-gear" style="color: var(--primary);"></i> Cài đặt thông tin chung Quỹ</h3>
          <button type="button" class="btn-close-fset" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-fund-settings" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên Đơn vị / Ban quản lý (trên Phiếu thu)</label>
              <input type="text" id="fset-org" class="form-control" value="${this.escapeHtml(s.organizationName)}" placeholder="VD: BAN QUẢN LÝ QUỸ CHUNG / DỰ ÁN">
            </div>
            <div class="finance-form-group full">
              <label>Dòng phụ dưới tên Đơn vị (trên Phiếu thu)</label>
              <input type="text" id="fset-suborg" class="form-control" value="${this.escapeHtml(s.subOrgName)}" placeholder="VD: Công ty CP ĐT XD và KT VNCN E&C">
            </div>
            <div class="finance-form-group full">
              <label>Tên Dự án mặc định (khi tạo đợt thu / tải mẫu Excel)</label>
              <input type="text" id="fset-project" class="form-control" value="${this.escapeHtml(s.projectName)}" placeholder="VD: Westlake Residential">
            </div>
            <div class="finance-form-group">
              <label>Người lập phiếu (trên Phiếu thu)</label>
              <input type="text" id="fset-issuer" class="form-control" value="${this.escapeHtml(s.receiptIssuer)}" placeholder="Họ tên người lập phiếu...">
            </div>
            <div class="finance-form-group">
              <label>Thủ quỹ (trên Phiếu thu)</label>
              <input type="text" id="fset-treasurer" class="form-control" value="${this.escapeHtml(s.treasurerName)}" placeholder="Họ tên thủ quỹ...">
            </div>
            <div class="finance-form-group full">
              <label>Mô tả / Ghi chú mặc định (khi tải mẫu đợt thu)</label>
              <input type="text" id="fset-desc" class="form-control" value="${this.escapeHtml(s.defaultDescription)}" placeholder="VD: Đơn vị quản lý: VNCN E&C">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-fset">Hủy</button>
            <button type="submit" class="button button-primary"><i class="fa-solid fa-floppy-disk"></i> Lưu cài đặt</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-fset').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    modal.querySelector('#form-fund-settings')?.addEventListener('submit', (e) => {
      e.preventDefault();
      this.fundData.fund_settings = {
        organizationName: modal.querySelector('#fset-org')?.value?.trim() || 'BAN QUẢN LÝ QUỸ CHUNG / DỰ ÁN',
        subOrgName: modal.querySelector('#fset-suborg')?.value?.trim() || 'Hệ thống Quản trị MAIO',
        projectName: modal.querySelector('#fset-project')?.value?.trim() || '',
        receiptIssuer: modal.querySelector('#fset-issuer')?.value?.trim() || '',
        treasurerName: modal.querySelector('#fset-treasurer')?.value?.trim() || '',
        defaultDescription: modal.querySelector('#fset-desc')?.value?.trim() || '',
      };
      this.saveFundLocal();
      close();
      if (tabContainer) this.renderFundTab(tabContainer);
      this.showToast('Đã lưu cài đặt thông tin chung!', 'success');
    });
  }

  openEditCampaignModal(campaign, tabContainer) {
    document.getElementById('fin-edit-cmp-modal')?.remove();
    const rawDue = String(campaign.dueDate || '').trim();
    const validIsoDue = /^\d{4}-\d{2}-\d{2}$/.test(rawDue) && Number(rawDue.slice(0, 4)) >= 1900 && Number(rawDue.slice(0, 4)) <= 2100 ? rawDue : todayIso();

    const modal = document.createElement('div');
    modal.id = 'fin-edit-cmp-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 520px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-pen-to-square" style="color: var(--primary);"></i> Sửa thông tin Đợt thu</h3>
          <button type="button" class="btn-close-ecmp" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-edit-campaign" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên đợt thu *</label>
              <input type="text" id="ecmp-name" class="form-control" value="${this.escapeHtml(campaign.name || '')}" required>
            </div>
            <div class="finance-form-group">
              <label>Dự án / Đơn vị</label>
              <input type="text" id="ecmp-project" class="form-control" value="${this.escapeHtml(campaign.projectName || '')}" placeholder="VD: ${this.escapeHtml(this.getFundSettings().projectName)}">
            </div>
            <div class="finance-form-group">
              <label>Hạn hoàn thành *</label>
              <input type="date" id="ecmp-due" class="form-control" value="${validIsoDue}" required>
            </div>
            <div class="finance-form-group full">
              <label>Mô tả / Ghi chú đợt thu</label>
              <textarea id="ecmp-desc" class="form-control" rows="3" style="height: auto; padding: 8px;" placeholder="Ghi chú phạm vi, đơn vị quản lý...">${this.escapeHtml(campaign.description || '')}</textarea>
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-ecmp">Hủy</button>
            <button type="submit" class="button button-primary"><i class="fa-solid fa-floppy-disk"></i> Lưu thay đổi</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-ecmp').forEach((b) => b.addEventListener('click', close));
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });

    modal.querySelector('#form-edit-campaign')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = modal.querySelector('#ecmp-name')?.value?.trim() || '';
      const projectName = modal.querySelector('#ecmp-project')?.value?.trim() || '';
      const dueDate = modal.querySelector('#ecmp-due')?.value || '';
      const description = modal.querySelector('#ecmp-desc')?.value?.trim() || '';
      if (!name) {
        this.showToast('Vui lòng nhập Tên đợt thu.', 'error');
        return;
      }
      campaign.name = name;
      campaign.projectName = projectName;
      campaign.dueDate = dueDate;
      campaign.description = description;
      this.saveFundLocal();
      close();
      if (tabContainer) this.renderFundTab(tabContainer);
      this.showToast(`Đã cập nhật thông tin đợt thu "${name}"!`, 'success');
    });
  }

  getAllKnownCampaignUnits() {
    const seen = new Map();
    const sortedCampaigns = this.getSortedCampaignEntries().map((e) => e.cmp);
    sortedCampaigns.forEach((cmp) => {
      this.getCampaignItemsNormalized(cmp).forEach((it) => {
        const raw = String(it.unitName || '').trim();
        if (!raw) return;
        const normKey = this.removeAccents(raw).replace(/\s+/g, ' ').trim();
        if (!normKey || normKey === 'cac don vi') return;
        if (!seen.has(normKey)) {
          seen.set(normKey, raw);
        }
      });
    });
    const list = Array.from(seen.values());
    return list.length > 0 ? list : ['TID', 'Trường Phát', 'TTT', 'KD'];
  }

  openCreateCampaignModal(tabContainer) {
    const existing = document.getElementById('fin-campaign-modal');
    if (existing) existing.remove();
    const fSettings = this.getFundSettings();
    const knownUnits = this.getAllKnownCampaignUnits();

    const modal = document.createElement('div');
    modal.id = 'fin-campaign-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-bullhorn" style="color: var(--primary);"></i> Tạo Đợt Thu Phí / Quỹ Mới</h3>
          <button type="button" class="btn-close-cmp" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-new-campaign" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group full">
              <label>Tên đợt thu *</label>
              <input type="text" id="cmp-name" class="form-control" placeholder="VD: Thu phí vệ sinh / gửi xe tháng 12" required>
            </div>
            <div class="finance-form-group">
              <label>Dự án / Đơn vị</label>
              <input type="text" id="cmp-project" class="form-control" value="${this.escapeHtml(fSettings.projectName)}" placeholder="VD: Westlake Residential">
            </div>
            <div class="finance-form-group">
              <label>Hạn hoàn thành *</label>
              <input type="date" id="cmp-due" class="form-control" value="${addMonthsIso(todayIso(), 1)}" required>
            </div>
            <div class="finance-form-group">
              <label>Thành tiền phải thu mặc định (VNĐ) *</label>
              <input type="text" id="cmp-amount" class="form-control" placeholder="500.000" required>
            </div>
            <div class="finance-form-group">
              <label>Mô tả / Ghi chú đợt thu</label>
              <input type="text" id="cmp-desc" class="form-control" placeholder="Ghi chú phạm vi, đơn vị quản lý...">
            </div>
            <div class="finance-form-group full">
              <div style="display: flex; justify-content: space-between; align-items: center; margin-bottom: 4px;">
                <label style="margin: 0;">Danh sách đơn vị thi công (gợi ý ${knownUnits.length} đơn vị mới nhất, mỗi dòng 1 tên) *</label>
                <button type="button" id="btn-clear-cmp-members" class="button button-outline button-sm" style="padding: 1px 8px; font-size: 0.72rem;">Xóa trống</button>
              </div>
              <textarea id="cmp-members" class="form-control" rows="7" style="height: auto; padding: 8px;" required>${this.escapeHtml(knownUnits.join('\n'))}</textarea>
            </div>
          </div>
          <div style="display: flex; justify-content: space-between; align-items: center; gap: 8px; margin-top: 16px; flex-wrap: wrap;">
            <div>
              <input type="file" id="modal-import-cmp-input" accept=".xlsx,.xls,.csv" style="display: none;">
              <button type="button" id="btn-modal-import-cmp-excel" class="button button-outline" style="color: #0284c7; border-color: #7dd3fc;" title="Tạo đợt thu nhanh bằng cách tải lên file Excel theo mẫu">
                <i class="fa-solid fa-file-import"></i> Nhập từ Excel (.xlsx)
              </button>
            </div>
            <div style="display: flex; justify-content: flex-end; gap: 8px;">
              <button type="button" class="button button-outline btn-close-cmp">Hủy</button>
              <button type="submit" class="button button-primary">Tạo đợt thu</button>
            </div>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-cmp').forEach((b) => b.addEventListener('click', close));
    const modalImportInput = modal.querySelector('#modal-import-cmp-input');
    modal.querySelector('#btn-modal-import-cmp-excel')?.addEventListener('click', () => modalImportInput?.click());
    modalImportInput?.addEventListener('change', async (e) => {
      const f = e.target.files?.[0];
      if (f) {
        close();
        await this.importCampaignFromExcel(f, tabContainer);
      }
    });
    modal.querySelector('#btn-clear-cmp-members')?.addEventListener('click', () => {
      const ta = modal.querySelector('#cmp-members');
      if (ta) {
        ta.value = '';
        ta.focus();
      }
    });
    this.bindMoneyInput(modal.querySelector('#cmp-amount'));

    modal.querySelector('#form-new-campaign')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = modal.querySelector('#cmp-name')?.value?.trim() || '';
      const projectName = modal.querySelector('#cmp-project')?.value?.trim() || '';
      const expectedDefault = this.parseFormattedNumber(modal.querySelector('#cmp-amount')?.value);
      const description = modal.querySelector('#cmp-desc')?.value?.trim() || '';
      const dueDate = modal.querySelector('#cmp-due')?.value || todayIso();
      const rawMembers = modal.querySelector('#cmp-members')?.value || '';
      const members = Array.from(new Set(rawMembers.split(/[\n,;]+/).map((s) => s.trim()).filter(Boolean)));

      if (!name || expectedDefault <= 0 || members.length === 0) {
        this.showToast('Vui lòng nhập đầy đủ Tên đợt thu, Thành tiền phải thu mặc định và Danh sách đơn vị.', 'error');
        return;
      }

      const newCmp = {
        id: `CMP-${Date.now()}`,
        name,
        projectName,
        description,
        amountPerPerson: expectedDefault,
        dueDate,
        items: members.map((u) => ({
          unitName: u,
          monthlyFee: expectedDefault,
          months: 1,
          expectedAmount: expectedDefault,
          fromDate: '',
          toDate: dueDate,
          signer: '',
          voucherStatus: 'Đủ số liệu - Chưa ký',
          note: '',
        })),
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
    const accounts = this.fundData.fund_accounts || [];
    const accMap = new Map(accounts.map((a) => [a.id, a]));

    // Lấy các giao dịch Thu đã có trong Sổ Nhật ký Thu - Chi (chưa liên kết với phiếu thu nào)
    const usedLedgerIds = new Set((this.fundData.fund_receipts || []).map((r) => r.ledgerId).filter(Boolean));
    const unitNorm = this.removeAccents(memberName);
    const unitInitials = unitNorm
      .split(/\s+/)
      .filter(Boolean)
      .map((w) => w[0])
      .join('');

    const availableIncomeLedgers = (this.fundData.fund_ledger || [])
      .filter((tx) => tx.type === 'Thu' && !usedLedgerIds.has(tx.id))
      .map((tx) => {
        const hay = this.removeAccents(`${tx.content} ${tx.party} ${tx.category} ${tx.note || ''}`);
        const isMatched =
          (unitNorm && hay.includes(unitNorm)) ||
          (unitInitials.length >= 2 && hay.includes(unitInitials));
        return { ...tx, isMatched };
      })
      .sort((a, b) => {
        if (a.isMatched !== b.isMatched) return a.isMatched ? -1 : 1;
        return String(b.date || '').localeCompare(String(a.date || ''));
      });

    const modal = document.createElement('div');
    modal.id = 'fin-receipt-input-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 520px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-hand-holding-dollar" style="color: var(--success);"></i> Ghi nhận Thu Quỹ</h3>
          <button type="button" class="btn-close-rec-in" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-record-receipt" style="padding: 16px 18px;">
          <div style="background: var(--bg-card-subtle); padding: 10px 12px; border-radius: 8px; margin-bottom: 12px; font-size: 0.82rem;">
            <div>Đợt thu: <strong>${this.escapeHtml(campaign.name)}</strong></div>
            <div>Đơn vị / Người nộp: <strong style="color: var(--primary);">${this.escapeHtml(memberName)}</strong></div>
          </div>

          <div style="border: 1px solid var(--border-color); border-radius: 8px; padding: 10px 12px; margin-bottom: 12px; background: var(--bg-card);">
            <div style="font-size: 0.76rem; font-weight: 700; color: var(--text-muted); margin-bottom: 6px;">Nguồn ghi nhận thu tiền</div>
            <div style="display: flex; gap: 12px; flex-wrap: wrap; font-size: 0.8rem; margin-bottom: 8px;">
              <label style="display: inline-flex; align-items: center; gap: 5px; cursor: pointer; font-weight: 600;">
                <input type="radio" name="rec-source-mode" value="new" checked>
                <span>Ghi nhận thu mới</span>
              </label>
              <label style="display: inline-flex; align-items: center; gap: 5px; cursor: pointer; font-weight: 600; color: #0284c7;">
                <input type="radio" name="rec-source-mode" value="existing" ${availableIncomeLedgers.length === 0 ? 'disabled' : ''}>
                <span>Chọn từ DS đã thu trước (${availableIncomeLedgers.length})</span>
              </label>
            </div>
            <div id="rec-existing-wrap" style="display: none;">
              <select id="rec-ledger-pick" class="form-control" style="height: 34px; font-size: 0.78rem;">
                <option value="">-- Chọn khoản đã thu trong Sổ Nhật ký --</option>
                ${availableIncomeLedgers
                  .map((tx) => {
                    const accName = accMap.get(tx.accountId)?.name || tx.accountId;
                    const tag = tx.isMatched ? '★ Gợi ý • ' : '';
                    return `<option value="${tx.id}">${tag}[${this.formatDateVN(tx.date)}] ${this.escapeHtml(tx.content || tx.party)} — ${this.escapeHtml(tx.category)} (+${this.formatMoney(tx.amount)} | ${this.escapeHtml(accName)})</option>`;
                  })
                  .join('')}
              </select>
              <div style="font-size: 0.71rem; color: var(--text-muted); margin-top: 4px;">
                <i class="fa-solid fa-circle-info"></i> Liên kết với khoản đã thu sẵn trong Sổ Nhật ký (không cộng trùng vào số dư Quỹ).
              </div>
            </div>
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
            <div class="finance-form-group">
              <label>Phương thức</label>
              <select id="rec-method" class="form-control">
                <option value="CK">Chuyển khoản (CK)</option>
                <option value="Tiền mặt">Tiền mặt</option>
              </select>
            </div>
            <div class="finance-form-group">
              <label>Nộp vào Quỹ / TK</label>
              <select id="rec-account" class="form-control">
                ${accounts.map((a) => `<option value="${a.id}">${this.escapeHtml(a.name)}</option>`).join('')}
              </select>
            </div>
            <div class="finance-form-group full">
              <label>Ghi chú</label>
              <input type="text" id="rec-note" class="form-control" placeholder="VD: Đã nhận qua MB...">
            </div>
            <div class="finance-form-group full" id="rec-sync-ledger-row">
              <label style="display: flex; align-items: center; gap: 6px; cursor: pointer; font-weight: 600;">
                <input type="checkbox" id="rec-sync-ledger" checked>
                <span>Đồng thời ghi vào Sổ Nhật ký Thu - Chi (cộng vào số dư Quỹ)</span>
              </label>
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

    const existingWrap = modal.querySelector('#rec-existing-wrap');
    const syncRow = modal.querySelector('#rec-sync-ledger-row');
    const ledgerPick = modal.querySelector('#rec-ledger-pick');

    modal.querySelectorAll('input[name="rec-source-mode"]').forEach((rad) => {
      rad.addEventListener('change', () => {
        const isExisting = rad.value === 'existing' && rad.checked;
        if (existingWrap) existingWrap.style.display = isExisting ? 'block' : 'none';
        if (syncRow) syncRow.style.display = isExisting ? 'none' : 'block';
        if (!isExisting && ledgerPick) ledgerPick.value = '';
      });
    });

    ledgerPick?.addEventListener('change', () => {
      const tx = availableIncomeLedgers.find((x) => x.id === ledgerPick.value);
      if (!tx) return;
      const amtEl = modal.querySelector('#rec-amount');
      const dtEl = modal.querySelector('#rec-date');
      const accEl = modal.querySelector('#rec-account');
      const noteEl = modal.querySelector('#rec-note');
      if (amtEl) amtEl.value = this.formatNumberDots(tx.amount);
      if (dtEl && tx.date) dtEl.value = tx.date;
      if (accEl && tx.accountId) accEl.value = tx.accountId;
      if (noteEl) noteEl.value = `Liên kết ${tx.voucherNo || 'Sổ quỹ'}: ${tx.content || ''} (${tx.category || ''})`.trim();
    });

    modal.querySelector('#form-record-receipt')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const sourceMode = modal.querySelector('input[name="rec-source-mode"]:checked')?.value || 'new';
      const selectedLedgerId = sourceMode === 'existing' ? (ledgerPick?.value || '') : '';
      if (sourceMode === 'existing' && !selectedLedgerId) {
        this.showToast('Vui lòng chọn 1 khoản đã thu trong danh sách Sổ Nhật ký.', 'error');
        return;
      }

      const amount = this.parseFormattedNumber(modal.querySelector('#rec-amount')?.value);
      const paidDate = modal.querySelector('#rec-date')?.value || todayIso();
      const method = modal.querySelector('#rec-method')?.value || 'CK';
      const accountId = modal.querySelector('#rec-account')?.value || accounts[0]?.id || 'TK-QUY-01';
      const note = modal.querySelector('#rec-note')?.value?.trim() || '';
      const syncLedger = sourceMode === 'new' && modal.querySelector('#rec-sync-ledger')?.checked;

      if (amount <= 0) {
        this.showToast('Số tiền nộp phải lớn hơn 0.', 'error');
        return;
      }

      const nextNum = (this.fundData.fund_receipts || []).length + 1;
      const receiptNo = `PT-${new Date().getFullYear()}-${String(nextNum).padStart(3, '0')}`;
      const newLedgerId = syncLedger ? `FL-REC-${Date.now()}` : '';
      this.fundData.fund_receipts.push({
        id: `REC-${Date.now()}`,
        receiptNo,
        campaignId: campaign.id,
        memberName,
        amount,
        paidDate,
        method,
        accountId,
        ledgerId: selectedLedgerId || newLedgerId || '',
        note,
      });

      if (syncLedger) {
        this.fundData.fund_ledger.push({
          id: newLedgerId,
          voucherNo: receiptNo,
          date: paidDate,
          type: 'Thu',
          accountId,
          toAccountId: '',
          category: 'Thu quỹ định kỳ / Đóng góp',
          amount,
          content: `${campaign.name} — ${memberName}`,
          party: memberName,
          note: note || method,
        });
      }

      this.saveFundLocal();
      close();
      this.renderFundTab(tabContainer);
      this.showToast(
        selectedLedgerId
          ? `Đã đối chiếu ${receiptNo} cho ${memberName} từ Sổ Nhật ký!`
          : `Đã ghi nhận ${receiptNo} cho ${memberName}!`,
        'success'
      );
    });
  }

  // ==================== MODAL XEM TRƯỚC & IN / TẢI PNG PHIẾU THU ====================
  openReceiptPreviewModal(receipt, campaign, tabContainer = null) {
    const existing = document.getElementById('fin-receipt-print-modal');
    if (existing) existing.remove();

    const fSettings = this.getFundSettings();
    const dateParts = String(receipt.paidDate || todayIso()).split('-');
    const day = dateParts[2] || '01';
    const month = dateParts[1] || '01';
    const year = dateParts[0] || '2026';
    const amountWords = numberToVietnameseWords(receipt.amount);
    const payerDisplayName = receipt.payerDisplayName || receipt.memberName || '';
    const reason = receipt.customReason || campaign?.name || 'Đóng góp quỹ chung';
    const issuerName = receipt.issuerName !== undefined ? receipt.issuerName : fSettings.receiptIssuer;
    const payerSigner = receipt.payerSigner || '';
    const treasurerName = receipt.treasurerName !== undefined ? receipt.treasurerName : fSettings.treasurerName;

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
                <div style="font-weight: 700; font-size: 0.96rem;">${this.escapeHtml(fSettings.organizationName)}</div>
                <div style="font-size: 0.85rem; color: #334155;">${this.escapeHtml(fSettings.subOrgName)}</div>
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

            <div class="receipt-row">Họ và tên người nộp tiền: <strong>${this.escapeHtml(payerDisplayName)}</strong></div>
            <div class="receipt-row">Lý do nộp: ${this.escapeHtml(reason)}</div>
            <div class="receipt-row">Phương thức thanh toán: <strong>${this.escapeHtml(receipt.method || 'Chuyển khoản')}</strong></div>
            <div class="receipt-row">Số tiền: <strong style="font-size: 1.12rem; color: #0f172a;">${this.formatMoney(receipt.amount)}</strong></div>
            <div class="receipt-row">Bằng chữ: <strong style="font-style: italic;">${this.escapeHtml(amountWords)}</strong></div>

            <div class="receipt-sign-grid">
              <div class="receipt-sign-col">
                <strong>Người lập phiếu</strong>
                <span>(Ký, họ tên)</span>
                ${issuerName ? `<div style="font-weight: 700; font-size: 0.92rem;">${this.escapeHtml(issuerName)}</div>` : ''}
              </div>
              <div class="receipt-sign-col">
                <strong>Người nộp tiền</strong>
                <span>(Ký, họ tên)</span>
                ${payerSigner ? `<div style="font-weight: 700; font-size: 0.92rem;">${this.escapeHtml(payerSigner)}</div>` : ''}
              </div>
              <div class="receipt-sign-col">
                <strong>Thủ quỹ</strong>
                <span>(Ký, họ tên)</span>
                ${treasurerName ? `<div style="font-weight: 700; font-size: 0.92rem;">${this.escapeHtml(treasurerName)}</div>` : ''}
              </div>
            </div>
          </div>
        </div>

        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 10px; background: var(--bg-card); flex-wrap: wrap;">
          <div style="display: flex; gap: 8px; align-items: center;">
            <button type="button" id="btn-undo-receipt-in-modal" class="button button-outline" style="color: var(--danger); border-color: #fecaca;">
              <i class="fa-solid fa-rotate-left"></i> Hoàn lại phiếu thu
            </button>
            <button type="button" id="btn-edit-receipt-info" class="button button-outline" style="color: #0284c7; border-color: #7dd3fc;">
              <i class="fa-solid fa-pen-to-square"></i> Sửa phiếu thu
            </button>
          </div>
          <div style="display: flex; gap: 10px; align-items: center;">
            <button type="button" class="button button-outline btn-close-rec-print">Đóng</button>
            <button type="button" id="btn-download-receipt-png" class="button button-outline" style="color: var(--success); border-color: var(--success);">
              <i class="fa-solid fa-image"></i> Tải ảnh PNG
            </button>
            <button type="button" id="btn-print-receipt-now" class="button button-primary" style="font-weight: 700;">
              <i class="fa-solid fa-print"></i> In Phiếu / Lưu PDF
            </button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-rec-print').forEach((b) => b.addEventListener('click', close));
    modal.querySelector('#btn-undo-receipt-in-modal')?.addEventListener('click', () => {
      close();
      this.undoCampaignReceipt(receipt.id, tabContainer);
    });
    modal.querySelector('#btn-edit-receipt-info')?.addEventListener('click', () => {
      close();
      this.openEditReceiptModal(receipt, campaign, tabContainer);
    });

    modal.querySelector('#btn-print-receipt-now')?.addEventListener('click', () => {
      const basePaperHtml = modal.querySelector('#receipt-paper-node')?.innerHTML || '';
      const w = window.open('', '_blank', 'width=860,height=720');
      if (!w) {
        this.showToast('Trình duyệt đã chặn cửa sổ in popup. Vui lòng cho phép popup.', 'error');
        return;
      }
      w.document.write(`
        <!DOCTYPE html><html><head><title>Phiếu Thu ${this.escapeHtml(receipt.receiptNo)}</title>
        <style>
          @page { size: A4 portrait; margin: 7mm 10mm; }
          * { box-sizing: border-box; }
          body { font-family: 'Times New Roman', serif; margin: 0; color: #0f172a; background: #fff; }
          .a4-two-copies {
            width: 100%;
            max-width: 190mm;
            height: 274mm;
            margin: 0 auto;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
          }
          .receipt-copy {
            position: relative;
            border: 1px solid #475569;
            padding: 12px 22px 14px;
            line-height: 1.42;
            height: 130mm;
            display: flex;
            flex-direction: column;
            justify-content: space-between;
          }
          .copy-tag {
            display: inline-block;
            font-size: 11px;
            font-style: italic;
            color: #334155;
            border: 1px solid #94a3b8;
            padding: 1px 7px;
            border-radius: 3px;
            margin-bottom: 4px;
          }
          .receipt-paper-header { display: flex; justify-content: space-between; align-items: flex-start; gap: 12px; margin-bottom: 6px; font-size: 13px; }
          .receipt-title-block { text-align: center; margin: 4px 0 10px; }
          .receipt-title-block h2 { margin: 0; font-size: 20px; letter-spacing: 0.04em; }
          .receipt-row { margin-bottom: 5px; font-size: 14px; }
          .receipt-sign-grid { display: grid; grid-template-columns: repeat(3, 1fr); gap: 12px; margin-top: 14px; text-align: center; }
          .receipt-sign-col strong { display: block; font-size: 13.5px; }
          .receipt-sign-col span { display: block; font-size: 12px; font-style: italic; margin-bottom: 66px; }
          .cut-divider {
            position: relative;
            border-top: 1.5px dashed #64748b;
            margin: 3mm 0;
            text-align: center;
          }
          .cut-divider span {
            position: relative;
            top: -9px;
            background: #fff;
            padding: 0 10px;
            font-size: 11px;
            color: #64748b;
            font-style: italic;
          }
          @media screen {
            body { padding: 12px; background: #e2e8f0; }
            .a4-two-copies { background: #fff; padding: 7mm 10mm; height: auto; min-height: 274mm; box-shadow: 0 4px 18px rgba(15,23,42,0.16); }
          }
        </style></head><body>
          <div class="a4-two-copies">
            <div class="receipt-copy">
              <div>
                <div style="text-align: right;"><span class="copy-tag">Liên 1: Lưu</span></div>
                ${basePaperHtml}
              </div>
            </div>
            <div class="cut-divider"><span>✂ Cắt đôi theo đường nét đứt</span></div>
            <div class="receipt-copy">
              <div>
                <div style="text-align: right;"><span class="copy-tag">Liên 2: Giao người nộp tiền</span></div>
                ${basePaperHtml}
              </div>
            </div>
          </div>
          <script>window.onload=function(){window.print();}</script>
        </body></html>
      `);
      w.document.close();
    });

    modal.querySelector('#btn-download-receipt-png')?.addEventListener('click', () => {
      this.downloadReceiptAsPng({
        receipt,
        day,
        month,
        year,
        reason,
        amountWords,
        payerDisplayName,
        issuerName,
        payerSigner,
        treasurerName,
      });
    });
  }

  openEditReceiptModal(receipt, campaign, tabContainer = null) {
    document.getElementById('fin-edit-receipt-modal')?.remove();
    const fSettings = this.getFundSettings();
    const payerDisplayName = receipt.payerDisplayName || receipt.memberName || '';
    const reason = receipt.customReason || campaign?.name || 'Đóng góp quỹ chung';
    const issuerName = receipt.issuerName !== undefined ? receipt.issuerName : fSettings.receiptIssuer;
    const payerSigner = receipt.payerSigner || '';
    const treasurerName = receipt.treasurerName !== undefined ? receipt.treasurerName : fSettings.treasurerName;

    const modal = document.createElement('div');
    modal.id = 'fin-edit-receipt-modal';
    modal.className = 'modal-overlay';
    modal.innerHTML = `
      <div class="modal-container" style="max-width: 540px; width: 92vw;">
        <div class="modal-header" style="padding: 14px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 1rem; font-weight: 700;"><i class="fa-solid fa-pen-to-square" style="color: var(--primary);"></i> Sửa thông tin Phiếu Thu</h3>
          <button type="button" class="btn-close-erec" style="background: none; border: none; font-size: 1.3rem; cursor: pointer;">&times;</button>
        </div>
        <form id="form-edit-receipt" style="padding: 16px 18px;">
          <div class="finance-form-grid">
            <div class="finance-form-group">
              <label>Số phiếu *</label>
              <input type="text" id="erec-no" class="form-control" value="${this.escapeHtml(receipt.receiptNo || '')}" required>
            </div>
            <div class="finance-form-group">
              <label>Ngày thu *</label>
              <input type="date" id="erec-date" class="form-control" value="${this.escapeHtml(receipt.paidDate || todayIso())}" required>
            </div>
            <div class="finance-form-group full">
              <label>Họ và tên người nộp tiền (hiển thị trên phiếu) *</label>
              <input type="text" id="erec-payer" class="form-control" value="${this.escapeHtml(payerDisplayName)}" required>
            </div>
            <div class="finance-form-group full">
              <label>Lý do nộp *</label>
              <textarea id="erec-reason" class="form-control" rows="2" style="height: auto; padding: 8px;" required>${this.escapeHtml(reason)}</textarea>
            </div>
            <div class="finance-form-group">
              <label>Phương thức thanh toán</label>
              <input type="text" id="erec-method" class="form-control" value="${this.escapeHtml(receipt.method || 'Chuyển khoản')}" placeholder="VD: Chuyển khoản / Tiền mặt">
            </div>
            <div class="finance-form-group">
              <label>Người nộp tiền</label>
              <input type="text" id="erec-payer-sign" class="form-control" value="${this.escapeHtml(payerSigner)}" placeholder="Họ tên người nộp tiền...">
            </div>
            <div class="finance-form-group">
              <label>Người lập phiếu</label>
              <input type="text" id="erec-issuer" class="form-control" value="${this.escapeHtml(issuerName)}" placeholder="Họ tên người lập phiếu...">
            </div>
            <div class="finance-form-group">
              <label>Thủ quỹ</label>
              <input type="text" id="erec-treasurer" class="form-control" value="${this.escapeHtml(treasurerName)}" placeholder="Họ tên thủ quỹ...">
            </div>
          </div>
          <div style="display: flex; justify-content: flex-end; gap: 8px; margin-top: 16px;">
            <button type="button" class="button button-outline btn-close-erec">Hủy</button>
            <button type="submit" class="button button-primary"><i class="fa-solid fa-floppy-disk"></i> Lưu & Xem phiếu</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(modal);
    const close = () => modal.remove();
    modal.querySelectorAll('.btn-close-erec').forEach((b) => b.addEventListener('click', () => {
      close();
      this.openReceiptPreviewModal(receipt, campaign, tabContainer);
    }));

    modal.querySelector('#form-edit-receipt')?.addEventListener('submit', (e) => {
      e.preventDefault();
      receipt.receiptNo = modal.querySelector('#erec-no')?.value?.trim() || receipt.receiptNo;
      receipt.paidDate = modal.querySelector('#erec-date')?.value || receipt.paidDate;
      receipt.payerDisplayName = modal.querySelector('#erec-payer')?.value?.trim() || receipt.memberName;
      receipt.customReason = modal.querySelector('#erec-reason')?.value?.trim() || '';
      receipt.method = modal.querySelector('#erec-method')?.value?.trim() || 'Chuyển khoản';
      receipt.payerSigner = modal.querySelector('#erec-payer-sign')?.value?.trim() || '';
      receipt.issuerName = modal.querySelector('#erec-issuer')?.value?.trim() || '';
      receipt.treasurerName = modal.querySelector('#erec-treasurer')?.value?.trim() || '';
      this.saveFundLocal();
      close();
      if (tabContainer) this.renderFundTab(tabContainer);
      this.openReceiptPreviewModal(receipt, campaign, tabContainer);
      this.showToast(`Đã cập nhật thông tin phiếu ${receipt.receiptNo}!`, 'success');
    });
  }

  downloadReceiptAsPng({ receipt, day, month, year, reason, amountWords, payerDisplayName, issuerName, payerSigner, treasurerName }) {
    const fSettings = this.getFundSettings();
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
    ctx.fillText(fSettings.organizationName, 64, 78);
    ctx.font = '19px "Times New Roman", serif';
    ctx.fillStyle = '#334155';
    ctx.fillText(fSettings.subOrgName, 64, 108);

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
    ctx.fillText(`Họ và tên người nộp tiền:  ${payerDisplayName || receipt.memberName}`, 64, 286);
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
      if (idx === 0 && issuerName) {
        ctx.font = 'bold 21px "Times New Roman", serif';
        ctx.fillText(issuerName, x, 678);
      } else if (idx === 1 && payerSigner) {
        ctx.font = 'bold 21px "Times New Roman", serif';
        ctx.fillText(payerSigner, x, 678);
      } else if (idx === 2 && treasurerName) {
        ctx.font = 'bold 21px "Times New Roman", serif';
        ctx.fillText(treasurerName, x, 678);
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
