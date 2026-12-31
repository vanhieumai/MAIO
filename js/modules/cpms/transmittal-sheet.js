/**
 * MAIO CPMS — Biên bản chuyển giao hồ sơ (Phiếu giao nhận / Transmittal)
 * Tự động nạp dữ liệu từ hồ sơ, hợp đồng và sinh Số tham chiếu chuẩn:
 *   YYMMDD.MaDuAn.MaBenA.TRN.MaBenB.STT (STT tăng dần theo từng Bên B)
 */

const STORAGE_ASSETS_KEY = 'maio_comment_sheet_assets_v1';

function showNotify(msg, type = 'info') {
  const old = document.getElementById('maio-tr-toast');
  if (old) old.remove();
  const el = document.createElement('div');
  el.id = 'maio-tr-toast';
  const bg = type === 'success' ? '#059669' : type === 'error' ? '#dc2626' : type === 'warning' ? '#d97706' : '#2563eb';
  el.style.cssText = `position:fixed;top:20px;right:20px;z-index:99999;background:${bg};color:#fff;padding:10px 16px;border-radius:8px;font-size:0.84rem;font-weight:600;box-shadow:0 10px 24px rgba(0,0,0,0.25);`;
  el.textContent = msg;
  document.body.appendChild(el);
  setTimeout(() => el.remove(), 3200);
}

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function fmtDateVN(isoOrVn) {
  if (!isoOrVn) return '';
  const m = String(isoOrVn).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(isoOrVn);
}

function toIsoDate(val) {
  if (!val) return '';
  const s = String(val).trim();
  if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
  const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : '';
}

function loadSavedAssets() {
  try {
    const raw = localStorage.getItem(STORAGE_ASSETS_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch (_) {
    return {};
  }
}

function loadQaqcSyncData(projectId = '', contract = null, toCompany = '') {
  const result = {
    projectName: '',
    location: '',
    investorLogo: '',
    tvgsLogo: '',
    generalContractorLogo: '',
    partnerLogo: '',
  };
  try {
    let qData = null;
    if (window.qaqcManager?.data?.projectSettings) {
      qData = window.qaqcManager.data;
    } else {
      for (let i = 0; i < localStorage.length; i++) {
        const k = localStorage.key(i);
        if (k && k.startsWith('maio_qaqc_data_')) {
          const parsed = JSON.parse(localStorage.getItem(k) || 'null');
          if (parsed && (parsed.projectSettings || parsed.projectsById)) {
            qData = parsed;
            if (parsed.projectSettings?.projectName || parsed.projectSettings?.investorLogo || parsed.projectSettings?.generalContractorLogo) break;
          }
        }
      }
    }
    if (!qData) return result;
    const cfg = (projectId && qData.projectsById?.[projectId]) || qData.projectSettings || {};
    result.projectName = String(cfg.projectName || '').trim();
    result.location = String(cfg.location || '').trim();
    result.investorLogo = String(cfg.investorLogo || '').trim();
    result.tvgsLogo = String(cfg.tvgsLogo || '').trim();
    result.generalContractorLogo = String(cfg.generalContractorLogo || '').trim();

    const isGroupA = String(contract?.group || 'B').toUpperCase() === 'A';
    if (isGroupA && result.investorLogo) {
      result.partnerLogo = result.investorLogo;
    } else {
      const norm = (s) => String(s || '').trim().toLowerCase();
      const targetNames = [toCompany, contract?.company_b].map(norm).filter(Boolean);
      const targetCno = norm(contract?.contract_no);
      const matched = (cfg.contractors || []).find((ct) => {
        if (!ct?.logo) return false;
        const cName = norm(ct.name);
        const cNo = norm(ct.contractNo);
        if (cName && targetNames.some((t) => cName === t || cName.includes(t) || t.includes(cName))) return true;
        if (targetCno && cNo && cNo.includes(targetCno)) return true;
        return false;
      });
      if (matched?.logo) result.partnerLogo = String(matched.logo).trim();
    }
  } catch (_) {}
  return result;
}

function saveAssets(assets) {
  try {
    localStorage.setItem(STORAGE_ASSETS_KEY, JSON.stringify(assets || {}));
  } catch (_) {}
}

function extractShortCode(contract, side = 'b') {
  if (!contract) return side === 'a' ? 'EC' : 'NT';
  const explicit = side === 'a' ? contract.code_a : (contract.code_b || contract.company_code);
  if (explicit && String(explicit).trim()) return String(explicit).trim().toUpperCase();

  const cno = String(contract.contract_no || '');
  const dashMatch = cno.match(/\/([A-Za-z0-9]+)-([A-Za-z0-9]+)$/);
  if (dashMatch) {
    return (side === 'a' ? dashMatch[1] : dashMatch[2]).toUpperCase();
  }

  const companyName = String(side === 'a' ? (contract.company_a || '') : (contract.company_b || '')).trim();
  if (/vncn\s*e&c/i.test(companyName)) return 'EC';
  if (/vinaenco|vec/i.test(companyName)) return 'VEC';
  const upperToken = companyName.split(/\s+/).find((w) => /^[A-Z0-9&]{2,6}$/.test(w) && !/^(CP|TNHH|TM|DV|XD|KT)$/i.test(w));
  if (upperToken) return upperToken.toUpperCase();

  const words = companyName.replace(/công ty|cổ phần|tnhh|xây dựng|kỹ thuật|thương mại|dịch vụ|việt nam/gi, ' ').trim().split(/\s+/).filter(Boolean);
  if (words.length >= 2) return words.map((w) => w[0]).join('').toUpperCase().slice(0, 5);
  return side === 'a' ? 'EC' : (words[0]?.slice(0, 4).toUpperCase() || 'NT');
}

function computeNextSeqForPartyB(partyBCode, currentDocId, allDocs = [], contracts = []) {
  const ctrMap = new Map((contracts || []).map((c) => [c.id, c]));
  const targetCode = String(partyBCode || '').trim().toUpperCase();
  let maxSeq = 0;
  (allDocs || []).forEach((d) => {
    if (!d || d.id === currentDocId || !d.transmittalSheet) return;
    const tr = d.transmittalSheet;
    const refStr = String(tr.refNo || '').trim();
    const refTrmMatch = refStr.match(/\.(?:TRN|TRM)\.([A-Z0-9_-]+)\.(\d{3})$/i);
    const c = ctrMap.get(d.contract_id);
    const dPartyB = String(tr.partyBCode || (refTrmMatch ? refTrmMatch[1] : '') || extractShortCode(c, 'b')).trim().toUpperCase();
    const refTargetCode = refTrmMatch ? refTrmMatch[1].toUpperCase() : '';
    if (targetCode && (dPartyB === targetCode || refTargetCode === targetCode)) {
      const m = refStr.match(/\.(\d{3})$/);
      const seqFromRef = Number(m ? m[1] : 0) || 0;
      const seqFromProp = Number(tr.seqNo) || 0;
      const num = Math.max(seqFromRef, seqFromProp);
      if (num > maxSeq) maxSeq = num;
    }
  });
  return maxSeq + 1;
}

function formatTransmittalRefNo({ issueDate, projectCode, partyACode, partyBCode, seqNo }) {
  const d = toIsoDate(issueDate) || new Date().toISOString().slice(0, 10);
  const yymmdd = `${d.slice(2, 4)}${d.slice(5, 7)}${d.slice(8, 10)}`;
  const seqStr = String(Math.max(1, Number(seqNo || 1))).padStart(3, '0');
  return `${yymmdd}.${(projectCode || 'CHC1').toUpperCase()}.${(partyACode || 'EC').toUpperCase()}.TRN.${(partyBCode || 'NT').toUpperCase()}.${seqStr}`;
}

function formatPaymentItemRefLabel(doc, contract, contracts = []) {
  const codeUp = String(doc?.doc_no || doc?.title || doc?.name || '').toUpperCase();
  const tokens = codeUp.split(/[.\-_/\s]+/).filter(Boolean);
  const hasTok = (kw) => tokens.some((t) => t === kw || new RegExp(`^${kw}\\d+$`).test(t));
  let dtype = String(doc?.category || doc?.doc_type || doc?.type || '').toUpperCase().trim();
  if (!['IPC', 'TT', 'VT', 'FS'].includes(dtype)) {
    if (hasTok('FS')) dtype = 'FS';
    else if (hasTok('TT')) dtype = 'TT';
    else if (hasTok('VT')) dtype = 'VT';
    else if (hasTok('IPC') || codeUp.includes('IPC')) dtype = 'IPC';
  }

  const typeTitleMap = {
    IPC: 'Hồ sơ thanh toán định kỳ',
    TT: 'Hồ sơ thanh toán',
    VT: 'Hồ sơ thanh toán vật tư',
    FS: 'Hồ sơ quyết toán',
  };
  if (!typeTitleMap[dtype]) {
    return doc?.title || doc?.doc_no || `Hồ sơ hợp đồng số: ${contract?.contract_no || ''}`.trim();
  }

  const seqM = String(doc?.doc_no || '').match(/(\d+)\s*$/);
  const seqStr = seqM ? String(Number(seqM[1])).padStart(2, '0') : '';
  const headPart = seqStr ? `${typeTitleMap[dtype]} ${seqStr}` : typeTitleMap[dtype];

  let rootContract = null;
  if (contract?.parent_id && Array.isArray(contracts) && contracts.length > 0) {
    const cMap = new Map(contracts.map((x) => [x.id, x]));
    let cur = contract;
    let guard = 0;
    while (cur?.parent_id && cMap.has(cur.parent_id) && guard < 10) {
      cur = cMap.get(cur.parent_id);
      guard++;
    }
    if (cur && cur.id !== contract.id) rootContract = cur;
  }

  const ctrNo = String(contract?.contract_no || doc?.contract_no || '').trim();
  const rootNo = String(rootContract?.contract_no || '').trim();
  const appM = ctrNo.match(/^APP[\s\-_]*(\d+)$/i);
  const pkgM = ctrNo.match(/^PKG[\s\-_]*(\d+)$/i);

  let ctrLabel = '';
  if (appM) {
    ctrLabel = `Phụ lục hợp đồng số ${Number(appM[1])}`;
    if (rootNo && rootNo !== ctrNo) ctrLabel += ` của Hợp đồng ${rootNo}`;
  } else if (pkgM) {
    ctrLabel = `Gói thầu số ${Number(pkgM[1])}`;
    if (rootNo && rootNo !== ctrNo) ctrLabel += ` của Hợp đồng ${rootNo}`;
  } else if (ctrNo) {
    ctrLabel = rootNo && rootNo !== ctrNo ? `${ctrNo} của Hợp đồng ${rootNo}` : `Hợp đồng ${ctrNo}`;
  }

  return ctrLabel ? `${headPart} - ${ctrLabel}` : headPart;
}

function parseSupportingItems(doc, contract, contracts = []) {
  const refLabel = formatPaymentItemRefLabel(doc, contract, contracts);
  const raw = String(doc?.supporting_docs || '').trim();
  if (!raw) {
    return [{
      refNo: refLabel,
      description: doc?.title || doc?.name || 'Hồ sơ đệ trình',
      status: 'Gốc',
      copies: '1',
      note: '',
    }];
  }

  const labelMap = {
    GTTT: 'Bảng thanh toán / Giấy đề nghị thanh toán',
    THKL: 'Bảng tổng hợp khối lượng',
    DGKL: 'Bảng diễn giải khối lượng',
    NTCL: 'Hồ sơ nghiệm thu chất lượng / Biên bản nghiệm thu',
    NTVL: 'Hồ sơ nghiệm thu vật liệu đầu vào',
    HC: 'Bản vẽ hoàn công',
    ASB: 'Bản vẽ hoàn công',
    HSK: 'Hồ sơ đính kèm khác',
  };

  const rows = [];
  raw.split(/[|;]+/).forEach((part) => {
    if (!part) return;
    const sep = part.indexOf(':') > 0 ? part.indexOf(':') : part.indexOf('=');
    if (sep <= 0) return;
    const code = part.slice(0, sep).trim().toUpperCase();
    const val = part.slice(sep + 1).trim();
    if (code === 'NOTE' || !val || val === '0') return;
    const qty = parseInt(val, 10);
    rows.push({
      refNo: refLabel,
      description: labelMap[code] || code,
      status: 'Gốc',
      copies: Number.isFinite(qty) && qty > 0 ? String(qty) : '1',
      note: '',
    });
  });

  if (rows.length === 0) {
    const codeUp = String(doc?.doc_no || doc?.title || doc?.name || '').toUpperCase();
    const tokens = codeUp.split(/[.\-_\/\s]+/).filter(Boolean);
    const hasTok = (kw) => tokens.some((t) => t === kw || new RegExp(`^${kw}\\d+$`).test(t));
    let dtype = String(doc?.category || doc?.doc_type || doc?.type || '').toUpperCase().trim();
    if (hasTok('FS')) dtype = 'FS';
    else if (hasTok('TT')) dtype = 'TT';
    else if (hasTok('VT')) dtype = 'VT';
    else if (hasTok('VO')) dtype = 'VO';
    else if (hasTok('IPC') || codeUp.includes('IPC')) dtype = 'IPC';
    const typeTitleMap = {
      IPC: 'Hồ sơ thanh toán định kỳ',
      TT: 'Hồ sơ thanh toán',
      VT: 'Hồ sơ thanh toán vật tư',
      FS: 'Hồ sơ quyết toán',
      VO: 'Hồ sơ phát sinh',
    };
    let desc = doc?.title || doc?.name || 'Hồ sơ đệ trình';
    if (typeTitleMap[dtype]) {
      const seqM = String(doc?.doc_no || '').match(/(\d+)\s*$/);
      const seqStr = seqM ? String(Number(seqM[1])).padStart(2, '0') : '';
      const withSeq = seqStr ? `${typeTitleMap[dtype]} đợt ${seqStr}` : typeTitleMap[dtype];
      const ctrNo = String(contract?.contract_no || doc?.contract_no || '').trim();
      const appM = ctrNo.match(/^APP[\s\-_]*(\d+)$/i);
      const ctrText = ctrNo ? (appM ? `Phụ lục hợp đồng số ${Number(appM[1])}` : `Hợp đồng số ${ctrNo}`) : '';
      desc = ctrText ? `${withSeq} - ${ctrText}` : withSeq;
    }
    rows.push({
      description: desc,
      status: 'Gốc',
      copies: '1',
      note: '',
    });
  }
  return [{
    refNo: refLabel,
    subRows: rows.map((r) => ({
      description: r.description || '',
      status: r.status || 'Gốc',
      copies: r.copies || '1',
      note: r.note || '',
    })),
  }];
}

function normalizeTransmittalItems(rawItems) {
  if (!Array.isArray(rawItems) || rawItems.length === 0) return [];
  const groups = [];
  rawItems.forEach((it) => {
    if (!it) return;
    if (Array.isArray(it.subRows) && it.subRows.length > 0) {
      groups.push({
        refNo: String(it.refNo || ''),
        subRows: it.subRows.map((sr) => ({
          description: String(sr?.description || ''),
          status: String(sr?.status || 'Gốc'),
          copies: String(sr?.copies || '1'),
          note: String(sr?.note || ''),
        })),
      });
    } else {
      const refVal = String(it.refNo || '');
      const sub = {
        description: String(it.description || ''),
        status: String(it.status || 'Gốc'),
        copies: String(it.copies || '1'),
        note: String(it.note || ''),
      };
      const prev = groups[groups.length - 1];
      if (prev && refVal && prev.refNo === refVal) {
        prev.subRows.push(sub);
      } else {
        groups.push({ refNo: refVal, subRows: [sub] });
      }
    }
  });
  return groups;
}

const PURPOSES = [
  { key: 'forInfo', label: 'ĐỂ CUNG CẤP THÔNG TIN' },
  { key: 'forAction', label: 'ĐỂ THỰC HIỆN' },
  { key: 'forPayment', label: 'ĐỂ THANH TOÁN' },
  { key: 'forApproval', label: 'ĐỂ PHÊ DUYỆT' },
  { key: 'forSign', label: 'ĐỂ KÝ' },
  { key: 'forStamp', label: 'ĐỂ ĐÓNG DẤU' },
];

export function buildTransmittalPrintableHtml(tr, assets = {}, qaqcSync = null) {
  const groups = normalizeTransmittalItems(tr.items);
  const qSync = qaqcSync || loadQaqcSyncData(tr.projectCode, null, tr.toCompany);

  const leftTopLogo = qSync.investorLogo || assets.leftLogo || '';
  const leftBotLogo = qSync.tvgsLogo || assets.consultantLogo || '';
  const rightTopLogo = qSync.generalContractorLogo || assets.rightLogo || '';
  const partnerLogo = tr.partnerLogo || qSync.partnerLogo || '';

  const leftTopHtml = leftTopLogo
    ? `<img src="${leftTopLogo}" style="max-height:42px; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="font-weight:800; font-size:15px; color:#0284c7; letter-spacing:0.5px;">VINAENCO</div>`;

  const leftBotHtml = leftBotLogo
    ? `<img src="${leftBotLogo}" style="max-height:38px; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="font-weight:700; font-size:13px; color:#0f172a; letter-spacing:0.6px;">ARTELIA<div style="font-size:8.5px; font-weight:400; color:#475569; font-style:italic;">Passion &amp; Solutions</div></div>`;

  const showPartnerLogoSlot = !tr.sendToTvgs;
  const rightLogoHtml = rightTopLogo
    ? `<img src="${rightTopLogo}" style="max-height:${showPartnerLogoSlot ? '42px' : '54px'}; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="display:inline-flex; font-weight:800; font-size:14px; border:1px solid #94a3b8;"><span style="background:#7f8c8d; color:#fff; padding:6px 8px;">VNCN</span><span style="background:#e67e22; color:#fff; padding:6px 8px;">E&amp;C</span></div>`;

  const partnerLogoHtml = partnerLogo
    ? `<img src="${partnerLogo}" style="max-height:38px; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="font-weight:700; font-size:11px; color:#334155;">${esc(tr.partyBCode || tr.toCompany || '')}</div>`;

  const purposesObj = tr.purposes || {};
  const renderCb = (p) => {
    const checked = Boolean(purposesObj[p.key]);
    return `<span style="display:inline-flex; align-items:center; gap:6px;">
      <span style="display:inline-block; width:11px; height:11px; border:1.2px solid #1e293b; text-align:center; line-height:10px; font-size:9.5px; font-weight:700;">${checked ? '✓' : '&nbsp;'}</span>
      <span style="color:#0284c7; font-size:11px; font-weight:500;">${esc(p.label)}</span>
    </span>`;
  };

  return `
    <div style="font-family: Arial, 'Segoe UI', Tahoma, sans-serif; color:#111827; font-size:11.5px; line-height:1.4; position:relative;">
      <!-- Header 3 cột -->
      <table style="width:100%; border-collapse:collapse; margin-bottom:12px;">
        <tr>
          <td style="width:23%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px;">${leftTopHtml}</td>
          <td style="width:54%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px 8px; font-weight:700; font-size:12px;">
            <div>${esc(tr.projectTitle || qSync.projectName || 'WESTLAKE RESIDENTIAL PROJECT')}</div>
            <div style="font-size:11.5px; margin-top:2px;">${esc(tr.projectAddress || qSync.location || 'Phu Thuong , Xuan La, Tay Ho, Hanoi')}</div>
          </td>
          <td ${showPartnerLogoSlot ? '' : 'rowspan="2"'} style="width:23%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:${showPartnerLogoSlot ? '6px' : '8px'};">${rightLogoHtml}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px;">${leftBotHtml}</td>
          <td style="border:1px solid #334155; text-align:center; vertical-align:middle; padding:8px; font-weight:700; font-size:14px; color:#0284c7; letter-spacing:0.4px;">
            BIÊN BẢN CHUYỂN GIAO HỒ SƠ
          </td>
          ${showPartnerLogoSlot ? `<td style="border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px;">${partnerLogoHtml}</td>` : ''}
        </tr>
      </table>

      <!-- Bảng thông tin 4x4 -->
      <table style="width:100%; border-collapse:collapse; margin-bottom:10px;">
        <tr>
          <td style="width:17%; border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Ban hành bởi:</td>
          <td style="width:36%; border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.issuedBy || 'VNCN E&C')}</td>
          <td style="width:15%; border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Gửi tới</td>
          <td style="width:32%; border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.toCompany || '')}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Người lập</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.preparedBy || '')}</td>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Địa chỉ</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.toAddress || '')}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Ngày ban hành</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center; color:#dc2626; font-weight:600;">${esc(fmtDateVN(tr.issueDate))}</td>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Người nhận</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.recipientName || '')}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">Số tham chiếu:</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center; color:#dc2626; font-weight:600;">${esc(tr.refNo || '')}</td>
          <td style="border:1px solid #334155; padding:5px 8px; color:#0284c7; font-style:italic;">C/C</td>
          <td style="border:1px solid #334155; padding:5px 8px; text-align:center;">${esc(tr.ccText || '')}</td>
        </tr>
      </table>

      <div style="color:#0284c7; font-style:italic; font-size:11.5px; margin:8px 0 6px 6px;">CHÚNG TÔI MUỐN CHUYỂN GIAO CÁC HỒ SƠ SAU:</div>

      <!-- Bảng danh sách hồ sơ chuyển giao -->
      <table style="width:100%; border-collapse:collapse; margin-bottom:14px;">
        <thead>
          <tr>
            <th style="width:6%; border:1px solid #334155; padding:6px 4px; text-align:center; color:#0284c7; font-weight:700;">Stt</th>
            <th style="width:27%; border:1px solid #334155; padding:6px 6px; text-align:center; color:#0284c7; font-weight:700;">Số tham chiếu</th>
            <th style="width:37%; border:1px solid #334155; padding:6px 8px; text-align:center; color:#0284c7; font-weight:700;">Mô tả</th>
            <th style="width:10%; border:1px solid #334155; padding:6px 4px; text-align:center; color:#0284c7; font-weight:700;">Tình<br>trạng</th>
            <th style="width:8%; border:1px solid #334155; padding:6px 4px; text-align:center; color:#0284c7; font-weight:700;">Số<br>bản</th>
            <th style="width:12%; border:1px solid #334155; padding:6px 6px; text-align:center; color:#0284c7; font-weight:700;">Ghi chú</th>
          </tr>
        </thead>
        <tbody>
          ${groups.length === 0 ? `
            <tr>
              <td style="border:1px solid #334155; padding:8px; text-align:center;">1</td>
              <td style="border:1px solid #334155; padding:8px;">—</td>
              <td style="border:1px solid #334155; padding:8px;">—</td>
              <td style="border:1px solid #334155; padding:8px; text-align:center;">Gốc</td>
              <td style="border:1px solid #334155; padding:8px; text-align:center;">1</td>
              <td style="border:1px solid #334155; padding:8px;"></td>
            </tr>
          ` : (() => {
            let stt = 0;
            return groups.map((grp) => {
              const span = grp.subRows.length;
              return grp.subRows.map((sr, subIdx) => {
                stt += 1;
                return `
                  <tr>
                    <td style="border:1px solid #334155; padding:6px 4px; text-align:center; vertical-align:middle;">${stt}</td>
                    ${subIdx === 0 ? `<td ${span > 1 ? `rowspan="${span}"` : ''} style="border:1px solid #334155; padding:6px 8px; text-align:center; vertical-align:middle;">${esc(grp.refNo || '')}</td>` : ''}
                    <td style="border:1px solid #334155; padding:6px 8px; vertical-align:middle; white-space:pre-line;">${esc(sr.description || '')}</td>
                    <td style="border:1px solid #334155; padding:6px 4px; text-align:center; vertical-align:middle;">${esc(sr.status || 'Gốc')}</td>
                    <td style="border:1px solid #334155; padding:6px 4px; text-align:center; vertical-align:middle;">${esc(sr.copies || '1')}</td>
                    <td style="border:1px solid #334155; padding:6px 6px; vertical-align:middle;">${esc(sr.note || '')}</td>
                  </tr>
                `;
              }).join('');
            }).join('');
          })()}
        </tbody>
      </table>

      <!-- Mục đích chuyển giao -->
      <table style="width:100%; border-collapse:collapse; margin-bottom:12px;">
        <tr>
          <td style="width:33%; padding:4px 8px; border:none;">${renderCb(PURPOSES[0])}</td>
          <td style="width:34%; padding:4px 8px; border:none;">${renderCb(PURPOSES[1])}</td>
          <td style="width:33%; padding:4px 8px; border:none;">${renderCb(PURPOSES[2])}</td>
        </tr>
        <tr>
          <td style="padding:4px 8px; border:none;">${renderCb(PURPOSES[3])}</td>
          <td style="padding:4px 8px; border:none;">${renderCb(PURPOSES[4])}</td>
          <td style="padding:4px 8px; border:none;">${renderCb(PURPOSES[5])}</td>
        </tr>
      </table>

      <div style="color:#0284c7; font-style:italic; font-size:11.5px; margin:6px 0 8px 6px;">Ý KIẾN ĐÁNH GIÁ BỔ SUNG:</div>
      ${tr.remarks ? `<div style="border:1px solid #cbd5e1; padding:6px 10px; margin-bottom:14px; min-height:28px; white-space:pre-line;">${esc(tr.remarks)}</div>` : '<div style="height:18px;"></div>'}

      <!-- Khung chữ ký 2 cột -->
      <table style="width:100%; border-collapse:collapse; margin-top:6px;">
        <tr>
          <td style="width:50%; border:1px solid #334155; text-align:center; padding:6px; font-weight:700; color:#0284c7; font-size:12px;">NGƯỜI GỬI</td>
          <td style="width:50%; border:1px solid #334155; text-align:center; padding:6px; font-weight:700; color:#0284c7; font-size:12px;">NGƯỜI NHẬN</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:8px 10px; vertical-align:top; height:108px;">
            <div style="color:#0284c7; font-style:italic; margin-bottom:28px;">Chữ ký :</div>
            <div style="text-align:center; font-weight:600; font-size:12px; min-height:18px; line-height:18px; margin-bottom:22px;">${esc(tr.senderSignName || tr.preparedBy || '') || '&nbsp;'}</div>
            <div style="color:#0284c7; font-style:italic;">Ngày: <span style="color:#dc2626; font-style:normal; font-weight:600;">${esc(fmtDateVN(tr.issueDate))}</span></div>
          </td>
          <td style="border:1px solid #334155; padding:8px 10px; vertical-align:top; height:108px;">
            <div style="color:#0284c7; font-style:italic; margin-bottom:28px;">Chữ ký :</div>
            <div style="text-align:center; font-weight:600; font-size:12px; min-height:18px; line-height:18px; margin-bottom:22px;">${esc(tr.receiverSignName || tr.recipientName || '') || '&nbsp;'}</div>
            <div style="color:#0284c7; font-style:italic;">Ngày: <span style="color:#dc2626; font-style:normal; font-weight:600;">${(String(tr.receiverSignName || tr.recipientName || '').trim() && tr.receiveDate) ? esc(fmtDateVN(tr.receiveDate)) : ''}</span></div>
          </td>
        </tr>
      </table>

      <div style="display:flex; justify-content:space-between; font-size:10px; color:#334155; margin-top:26px; padding-top:6px;">
        <span>${esc(tr.footerLeft || `${tr.projectCode || 'CHC1'} – Transmittal`)}</span>
        <span>Ref: ${esc(tr.refNo || '')}</span>
        <span>1/1</span>
      </div>
    </div>
  `;
}

export function openTransmittalModal({
  doc,
  contract,
  project,
  allDocs = [],
  contracts = [],
  initialPartnerRole = '',
  onSave,
  onUploadToDrive,
  onSyncTvgsCode,
}) {
  if (!doc) return;
  const existing = doc.transmittalSheet || null;
  const assets = loadSavedAssets();

  const isGroupA = String(contract?.group || 'B').toUpperCase() === 'A';
  const contractNumber = String(contract?.contract_no || contract?.contract_number || contract?.code || doc?.contract_no || '').trim();
  const contractScope = String(contract?.scope_of_work || contract?.scope || doc?.scope || '').trim();
  const rawCodeA = extractShortCode(contract, 'a') || 'CLI';
  const rawCodeB = extractShortCode(contract, 'b') || 'NT';
  // Tổng thầu (Maincon) là Bên B ở HĐ Nhóm A và Bên A ở HĐ Nhóm B
    const mainconCode = isGroupA
      ? (String((rawCodeB && rawCodeB !== 'NT' ? rawCodeB : '') || (project?.maincon_code && project.maincon_code !== 'VNCN' ? project.maincon_code : '') || 'EC').trim().toUpperCase())
      : (String((rawCodeA && rawCodeA !== 'CLI' ? rawCodeA : '') || (project?.maincon_code && project.maincon_code !== 'VNCN' ? project.maincon_code : '') || 'EC').trim().toUpperCase());
  const partnerCode = isGroupA ? rawCodeA : rawCodeB;

  const partyACode = existing?.partyACode || mainconCode;
  const partyBCode = existing?.partyBCode || partnerCode;
  const projectCode = existing?.projectCode || String(project?.code || 'CHC1').trim().toUpperCase() || 'CHC1';
  const todayIso = new Date().toISOString().slice(0, 10);
  const issueDate = toIsoDate(existing?.issueDate) || todayIso;
  const seqNo = existing?.seqNo || computeNextSeqForPartyB(partyBCode, doc.id, allDocs, contracts);
  const autoRefNo = formatTransmittalRefNo({ issueDate, projectCode, partyACode, partyBCode, seqNo });

  const projectContracts = (contracts || []).filter((c) => !c.project_id || !project?.id || c.project_id === project.id);
  const tvgsCandidates = projectContracts.filter(
    (c) =>
      c.category === 'Consultancy' ||
      /tư vấn giám sát|tvgs|artelia/i.test(`${c.company_b || ''} ${c.scope_of_work || ''}`)
  );
  const tvgsContract =
    tvgsCandidates.find((c) => /tư vấn giám sát|tvgs|artelia/i.test(`${c.company_b || ''} ${c.scope_of_work || ''}`)) ||
    tvgsCandidates[0] ||
    null;

  const tvgsMapByCode = new Map();
  tvgsCandidates.forEach((c) => {
    const code = String(c.code_b || c.company_code || extractShortCode(c, 'b') || '').trim().toUpperCase();
    if (code && !tvgsMapByCode.has(code)) {
      tvgsMapByCode.set(code, {
        code,
        name: c.company_b || code,
        address: /artelia/i.test(c.company_b || '') ? 'VP tư vấn Artelia' : '',
        rep: c.rep_b || '',
      });
    }
  });

  const defaultTvgsCode =
    String(
      project?.supcon_code ||
      project?.tvgs_code ||
      (tvgsContract ? (tvgsContract.code_b || tvgsContract.company_code || extractShortCode(tvgsContract, 'b')) : '') ||
      'ART'
    ).trim().toUpperCase() || 'ART';
  const defaultTvgsName = tvgsContract?.company_b || 'ARTELIA';
  const defaultTvgsAddress = /artelia/i.test(defaultTvgsName) ? 'VP tư vấn Artelia' : '';
  const defaultTvgsRep = tvgsContract?.rep_b || '';

  const cdtContract = projectContracts.find((c) => String(c.group || '').toUpperCase() === 'A') || null;
  const defaultCdtCode = String(project?.client_code || (cdtContract ? extractShortCode(cdtContract, 'a') : '') || 'VEC').trim().toUpperCase();
  const defaultCdtName = cdtContract?.company_a || project?.client || 'Chủ đầu tư';
  const defaultCdtAddress = cdtContract?.address_a || project?.location || '';
  const defaultCdtRep = cdtContract?.rep_a || '';

  // Thông tin đối tác của Tổng thầu (không chọn TVGS)
  const defaultIssuedBy = isGroupA
    ? (contract?.company_b || 'Công ty Cổ phần Đầu tư Xây dựng và Kỹ thuật VNCN E&C')
    : (contract?.company_a || 'Công ty Cổ phần Đầu tư Xây dựng và Kỹ thuật VNCN E&C');
  const defaultMainconAddress = (isGroupA ? contract?.address_b : contract?.address_a) || project?.location || '';
  const defaultMainconRep = (isGroupA ? contract?.rep_b : contract?.rep_a) || '';
  const defaultPartnerCompany = isGroupA
    ? (contract?.company_a || '')
    : (contract?.company_b || '');
  const defaultPartnerRole = existing?.partnerRole || (existing?.sendToTvgs ? 'tvgs' : (initialPartnerRole || (isGroupA ? 'cdt' : 'subcon')));
  const isInitTvgs = !existing && defaultPartnerRole === 'tvgs';
  const initPartyBCode = isInitTvgs ? defaultTvgsCode : partyBCode;
  const initSeqNo = isInitTvgs ? computeNextSeqForPartyB(defaultTvgsCode, doc.id, allDocs, contracts) : seqNo;
  const initAutoRefNo = formatTransmittalRefNo({ issueDate, projectCode, partyACode, partyBCode: initPartyBCode, seqNo: initSeqNo });
  const defaultPartnerAddress = isGroupA
    ? (contract?.address_a || project?.location || '')
    : (contract?.address_b || '');
  const defaultPartnerRep = isGroupA
    ? (contract?.rep_a || '')
    : (contract?.rep_b || '');

  const qaqcInitSync = loadQaqcSyncData(project?.id || projectCode, contract, existing?.toCompany || (isInitTvgs ? defaultTvgsName : defaultPartnerCompany));

  const state = {
    projectTitle: existing?.projectTitle || (qaqcInitSync.projectName || project?.name || 'WESTLAKE RESIDENTIAL PROJECT').toUpperCase(),
    projectAddress: existing?.projectAddress || qaqcInitSync.location || project?.location || 'Phu Thuong , Xuan La, Tay Ho, Hanoi',
    projectCode,
    partyACode,
    partyBCode: initPartyBCode,
    seqNo: initSeqNo,
    partnerRole: defaultPartnerRole,
    sendToTvgs: defaultPartnerRole === 'tvgs' || Boolean(existing?.sendToTvgs),
    tvgsCode: existing?.tvgsCode || defaultTvgsCode,
    partnerLogo: existing?.partnerLogo || qaqcInitSync.partnerLogo || '',
    issuedBy: existing?.issuedBy || defaultIssuedBy,
    preparedBy: existing?.preparedBy || 'Mai Văn Hiếu',
    issueDate,
    refNo: existing?.refNo || initAutoRefNo,
    toCompany: existing?.toCompany || (isInitTvgs || existing?.sendToTvgs ? defaultTvgsName : defaultPartnerCompany),
    toAddress: existing?.toAddress ?? (isInitTvgs || existing?.sendToTvgs ? defaultTvgsAddress : defaultPartnerAddress),
    recipientName: existing?.recipientName ?? String(doc?.recipient || '').trim(),
    ccText: existing?.ccText ?? 'C/C',
    items: Array.isArray(existing?.items) && existing.items.length > 0
      ? normalizeTransmittalItems(existing.items)
      : parseSupportingItems(doc, contract, contracts),
    purposes: {
      forInfo: Boolean(existing?.purposes?.forInfo),
      forAction: Boolean(existing?.purposes?.forAction),
      forPayment: Boolean(existing?.purposes?.forPayment ?? (doc.category === 'IPC')),
      forApproval: Boolean(existing?.purposes?.forApproval),
      forSign: Boolean(existing?.purposes?.forSign),
      forStamp: Boolean(existing?.purposes?.forStamp),
    },
    remarks: existing?.remarks || '',
    senderSignName: existing?.senderSignName || existing?.preparedBy || 'Mai Văn Hiếu',
    receiverSignName: (existing?.recipientName ?? String(doc?.recipient || '').trim())
      ? (existing?.receiverSignName || existing?.recipientName || String(doc?.recipient || '').trim())
      : '',
    receiveDate: existing?.receiveDate
      ? toIsoDate(existing.receiveDate)
      : ((existing?.recipientName ?? String(doc?.recipient || '').trim()) ? issueDate : ''),
  };

  document.getElementById('tr-sheet-modal')?.remove();
  const modal = document.createElement('div');
  modal.id = 'tr-sheet-modal';
  modal.className = 'modal-overlay';
  modal.innerHTML = `
    <div class="modal-container" style="width:96vw; max-width:1280px; max-height:92vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
      <div style="padding:10px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; background:var(--bg-card);">
        <div style="display:flex; align-items:center; gap:10px; flex-wrap:wrap; min-width:0;">
          <h3 style="margin:0; font-size:1rem;"><i class="fa-solid fa-paper-plane" style="color:#0284c7;"></i> Biên bản chuyển giao hồ sơ (Phiếu giao nhận)</h3>
          <span id="tr-header-ref-badge" class="badge" style="background:#e0f2fe; color:#0369a1; font-family:monospace;">${esc(state.refNo)}</span>
          ${(contractNumber || contractScope) ? `
            <div style="padding:4px 10px; border-radius:8px; background:var(--bg-card-subtle); border:1px solid var(--border-color); display:flex; flex-direction:column; gap:1px; font-size:0.74rem; max-width:360px;">
              ${contractNumber ? `
                <div style="display:flex; align-items:center; gap:5px; color:var(--text-main);">
                  <span style="color:var(--text-muted);">Số HĐ:</span>
                  <strong style="color:var(--primary);">${esc(contractNumber)}</strong>
                  <button type="button" id="tr-btn-copy-contract" title="Copy số hợp đồng" style="background:none; border:none; padding:0 2px; cursor:pointer; color:var(--primary); font-size:0.72rem;"><i class="fa-regular fa-copy"></i></button>
                </div>
              ` : ''}
              ${contractScope ? `
                <div style="color:var(--text-secondary); white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(contractScope)}">
                  <span style="color:var(--text-muted);">Hạng mục:</span> <strong>${esc(contractScope)}</strong>
                </div>
              ` : ''}
            </div>
          ` : ''}
        </div>
        <div style="display:flex; gap:8px; flex-wrap:wrap;">
          <button type="button" id="tr-btn-assets" class="button button-outline button-sm" title="Cài đặt Logo Dự án / Tư vấn / Nhà thầu"><i class="fa-solid fa-images"></i> Logo</button>
          <button type="button" id="tr-btn-save" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu phiếu</button>
          <button type="button" id="tr-btn-print" class="button button-outline button-sm" style="color:#dc2626; border-color:#fecaca;"><i class="fa-solid fa-file-pdf"></i> Xuất PDF / In</button>
          <button type="button" id="tr-btn-word" class="button button-outline button-sm" style="color:#0284c7; border-color:#bae6fd;"><i class="fa-solid fa-file-word"></i> Tải Word</button>
          <button type="button" id="tr-btn-drive" class="button button-outline button-sm" style="color:#059669; border-color:#a7f3d0;"><i class="fa-brands fa-google-drive"></i> Lưu lên Drive</button>
          <button type="button" id="tr-btn-close" class="button button-outline button-sm">Đóng</button>
        </div>
      </div>

      <div style="flex:1; overflow:auto; display:grid; grid-template-columns:minmax(360px, 1.05fr) minmax(420px, 1.15fr); gap:14px; padding:14px 18px; background:var(--bg-body);">
        <!-- Cột trái: Nhập liệu -->
        <div style="display:flex; flex-direction:column; gap:10px; min-width:0;">
          <div class="card" style="padding:12px 14px;">
            <div style="font-weight:700; font-size:0.84rem; margin-bottom:8px; color:var(--primary);">1. Thông tin chung &amp; Đối tác</div>
            <div style="display:flex; align-items:center; justify-content:space-between; flex-wrap:wrap; gap:8px; padding:8px 10px; border-radius:8px; border:1px solid rgba(56,189,248,0.4); background:rgba(14,165,233,0.12); margin-bottom:10px;">
              <div style="display:flex; align-items:center; flex-wrap:wrap; gap:12px;">
                <label style="display:inline-flex; align-items:center; gap:5px; cursor:pointer; font-size:0.78rem; font-weight:700; color:#0284c7; margin:0;">
                  <input type="checkbox" class="tr-partner-role-cb" data-role="cdt" ${state.partnerRole === 'cdt' ? 'checked' : ''}>
                  <span>Chủ đầu tư</span>
                </label>
                <label style="display:inline-flex; align-items:center; gap:5px; cursor:pointer; font-size:0.78rem; font-weight:700; color:#0284c7; margin:0;">
                  <input type="checkbox" class="tr-partner-role-cb" data-role="tvgs" ${state.partnerRole === 'tvgs' ? 'checked' : ''}>
                  <span>TVGS</span>
                </label>
                <label style="display:inline-flex; align-items:center; gap:5px; cursor:pointer; font-size:0.78rem; font-weight:700; color:#0284c7; margin:0;">
                  <input type="checkbox" class="tr-partner-role-cb" data-role="maincon" ${state.partnerRole === 'maincon' ? 'checked' : ''}>
                  <span>Tổng thầu</span>
                </label>
                <label style="display:inline-flex; align-items:center; gap:5px; cursor:pointer; font-size:0.78rem; font-weight:700; color:#0284c7; margin:0;">
                  <input type="checkbox" class="tr-partner-role-cb" data-role="subcon" ${state.partnerRole === 'subcon' ? 'checked' : ''}>
                  <span>Nhà thầu TC</span>
                </label>
              </div>
              <div id="tr-tvgs-code-wrap" style="display:${state.sendToTvgs ? 'inline-flex' : 'none'}; align-items:center; gap:6px;">
                <span style="font-size:0.74rem; color:#0369a1; font-weight:600; white-space:nowrap;">Mã TVGS:</span>
                <input type="text" id="tr-tvgs-code" list="tr-tvgs-list" class="form-control font-mono" value="${esc(state.tvgsCode)}" style="width:120px; height:26px; padding:2px 7px; font-size:0.76rem; font-weight:700; text-transform:uppercase;">
                <datalist id="tr-tvgs-list">
                  ${Array.from(tvgsMapByCode.values()).map((tv) => `<option value="${esc(tv.code)}">${esc(tv.name)}</option>`).join('')}
                </datalist>
              </div>
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:8px; font-size:0.8rem;">
              <div>
                <label class="form-label">Ban hành bởi</label>
                <input type="text" id="tr-issued-by" class="form-control" value="${esc(state.issuedBy)}">
              </div>
              <div>
                <label class="form-label">Gửi tới</label>
                <input type="text" id="tr-to-company" class="form-control" value="${esc(state.toCompany)}">
              </div>
              <div>
                <label class="form-label">Người lập / Người gửi</label>
                <input type="text" id="tr-prepared-by" class="form-control" value="${esc(state.preparedBy)}">
              </div>
              <div>
                <label class="form-label">Địa chỉ</label>
                <input type="text" id="tr-to-address" class="form-control" value="${esc(state.toAddress)}">
              </div>
              <div>
                <label class="form-label">Ngày ban hành</label>
                <input type="date" id="tr-issue-date" class="form-control" value="${esc(state.issueDate)}">
              </div>
              <div>
                <label class="form-label">Người nhận</label>
                <input type="text" id="tr-recipient-name" class="form-control" value="${esc(state.recipientName)}" placeholder="VD: Đỗ Khánh Vân">
              </div>
              <div>
                <label class="form-label" id="tr-ref-label">${state.sendToTvgs ? 'Số BB / Số tham chiếu (nhập thủ công)' : 'Số tham chiếu'}</label>
                <input type="text" id="tr-ref-no" class="form-control font-mono" value="${esc(state.refNo)}" placeholder="${state.sendToTvgs ? 'Nhập số BB thủ công...' : ''}">
              </div>
              <div>
                <label class="form-label">C/C</label>
                <input type="text" id="tr-cc" class="form-control" value="${esc(state.ccText)}">
              </div>
            </div>
            <div style="display:flex; align-items:center; justify-content:space-between; gap:8px; margin-top:10px; padding-top:8px; border-top:1px dashed var(--border-color); flex-wrap:wrap;">
              <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.74rem; padding:4px 10px; color:#059669; border-color:#a7f3d0;">
                <i class="fa-solid fa-paperclip"></i> Đính kèm bản scan (Lưu Drive)
                <input type="file" id="tr-file-scan" accept=".pdf,image/*,.doc,.docx" style="display:none;">
              </label>
              <div id="tr-scan-status" style="display:inline-flex; align-items:center; gap:6px; font-size:0.75rem; min-width:0;">
                ${state.scanFile?.name ? `
                  <i class="fa-brands fa-google-drive" style="color:#059669;"></i>
                  ${state.scanFile.url
                    ? `<a href="${esc(state.scanFile.url)}" target="_blank" style="color:#059669; font-weight:700; text-decoration:underline; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(state.scanFile.drivePath || state.scanFile.name)}">${esc(state.scanFile.name)}</a>`
                    : `<span style="color:#059669; font-weight:700; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${esc(state.scanFile.name)}</span>`}
                  <button type="button" id="tr-clear-scan" title="Xóa bản scan đính kèm" style="background:none; border:none; padding:0 4px; cursor:pointer; color:var(--danger); font-weight:700;">&times;</button>
                ` : `<span style="font-size:0.72rem; color:var(--text-muted);">Chưa đính kèm bản scan</span>`}
              </div>
            </div>
          </div>

          <div class="card" style="padding:12px 14px;">
            <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px; gap:8px;">
              <div style="font-weight:700; font-size:0.84rem; color:var(--primary);">2. Danh sách hồ sơ chuyển giao</div>
              <button type="button" id="tr-add-row" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
            </div>
            <div id="tr-items-editor" style="display:flex; flex-direction:column; gap:8px;"></div>
          </div>

          <div class="card" style="padding:12px 14px;">
            <div style="font-weight:700; font-size:0.84rem; margin-bottom:8px; color:var(--primary);">3. Mục đích chuyển giao &amp; Ghi chú</div>
            <div style="display:grid; grid-template-columns:repeat(3, 1fr); gap:6px; font-size:0.76rem; margin-bottom:10px;">
              ${PURPOSES.map((p) => `
                <label style="display:flex; align-items:center; gap:5px; cursor:pointer;">
                  <input type="checkbox" class="tr-purpose-cb" data-key="${p.key}" ${state.purposes[p.key] ? 'checked' : ''}>
                  <span>${esc(p.label)}</span>
                </label>
              `).join('')}
            </div>
            <div style="display:grid; grid-template-columns:1fr 1fr; gap:8px; font-size:0.8rem; margin-bottom:8px;">
              <div>
                <label class="form-label">Tên ký Người gửi</label>
                <input type="text" id="tr-sender-sign" class="form-control" value="${esc(state.senderSignName)}">
              </div>
              <div>
                <label class="form-label">Tên ký Người nhận</label>
                <input type="text" id="tr-receiver-sign" class="form-control" value="${esc(state.receiverSignName)}">
              </div>
            </div>
            <div>
              <label class="form-label" style="font-size:0.78rem;">Ý kiến đánh giá bổ sung</label>
              <textarea id="tr-remarks" class="form-control" rows="2" style="height:auto; padding:6px 8px;">${esc(state.remarks)}</textarea>
            </div>
          </div>
        </div>

        <!-- Cột phải: Xem trước bản in -->
        <div class="tr-preview-paper" style="padding:14px; overflow:auto; background:#ffffff; color:#111827; border:1px solid var(--border-color); border-radius:10px;">
          <div style="font-size:0.76rem; font-weight:700; color:#64748b; margin-bottom:8px; text-transform:uppercase;">Xem trước bản in (A4)</div>
          <div id="tr-preview-box"></div>
        </div>
      </div>
    </div>
  `;
  document.body.appendChild(modal);

  modal.querySelector('#tr-btn-copy-contract')?.addEventListener('click', async () => {
    if (!contractNumber) return;
    try {
      await navigator.clipboard.writeText(contractNumber);
      onToast?.(`Đã copy số HĐ: ${contractNumber}`, 'success');
    } catch (_) {}
  });

  const previewEl = modal.querySelector('#tr-preview-box');
  const itemsEditor = modal.querySelector('#tr-items-editor');

  const refreshPreview = () => {
    const qSync = loadQaqcSyncData(project?.id || state.projectCode, contract, state.toCompany);
    if (!state.sendToTvgs && qSync.partnerLogo) state.partnerLogo = qSync.partnerLogo;
    if (previewEl) previewEl.innerHTML = buildTransmittalPrintableHtml(state, loadSavedAssets(), qSync);
    const badge = modal.querySelector('#tr-header-ref-badge');
    if (badge) badge.textContent = state.refNo || '—';
  };

  const renderItemsEditor = () => {
    if (!itemsEditor) return;
    itemsEditor.innerHTML = state.items.map((it, idx) => `
      <div style="border:1px solid var(--border-color); border-radius:8px; padding:8px 10px; background:var(--bg-card-subtle); display:flex; flex-direction:column; gap:8px; font-size:0.78rem;">
        <div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">
          <strong>Dòng #${idx + 1}</strong>
          <div style="display:flex; align-items:center; gap:6px;">
            <button type="button" class="button button-outline button-sm tr-add-desc" data-idx="${idx}" style="padding:2px 8px; font-size:0.72rem; color:#0284c7; border-color:#bae6fd;"><i class="fa-solid fa-plus"></i> Thêm mô tả</button>
            <button type="button" class="button button-outline button-sm tr-del-row" data-idx="${idx}" style="padding:2px 7px; color:var(--danger);" title="Xóa dòng tham chiếu này"><i class="fa-solid fa-trash"></i></button>
          </div>
        </div>
        <div>
          <label style="font-size:0.7rem; color:var(--text-muted);">Số tham chiếu</label>
          <input type="text" class="form-control tr-group-ref" data-idx="${idx}" value="${esc(it.refNo)}">
        </div>
        <div style="display:flex; flex-direction:column; gap:6px;">
          ${(it.subRows || []).map((sr, subIdx) => `
            <div style="border:1px dashed var(--border-color); border-radius:6px; padding:6px 8px; background:var(--bg-card); display:flex; flex-direction:column; gap:6px;">
              <div style="display:flex; justify-content:space-between; align-items:center;">
                <span style="font-size:0.71rem; font-weight:600; color:var(--text-secondary);">Mô tả #${subIdx + 1}</span>
                ${(it.subRows || []).length > 1 ? `<button type="button" class="button button-outline button-sm tr-del-desc" data-idx="${idx}" data-sub="${subIdx}" style="padding:0 6px; font-size:0.68rem; color:var(--danger);" title="Xóa mô tả này">&times;</button>` : ''}
              </div>
              <div>
                <input type="text" class="form-control tr-sub-field" data-idx="${idx}" data-sub="${subIdx}" data-field="description" value="${esc(sr.description)}" placeholder="Nhập mô tả hồ sơ...">
              </div>
              <div style="display:grid; grid-template-columns:1fr 70px 1fr; gap:6px;">
                <div>
                  <label style="font-size:0.68rem; color:var(--text-muted);">Tình trạng</label>
                  <input type="text" class="form-control tr-sub-field" data-idx="${idx}" data-sub="${subIdx}" data-field="status" value="${esc(sr.status)}">
                </div>
                <div>
                  <label style="font-size:0.68rem; color:var(--text-muted);">Số bản</label>
                  <input type="text" class="form-control tr-sub-field" data-idx="${idx}" data-sub="${subIdx}" data-field="copies" value="${esc(sr.copies)}">
                </div>
                <div>
                  <label style="font-size:0.68rem; color:var(--text-muted);">Ghi chú</label>
                  <input type="text" class="form-control tr-sub-field" data-idx="${idx}" data-sub="${subIdx}" data-field="note" value="${esc(sr.note)}">
                </div>
              </div>
            </div>
          `).join('')}
        </div>
      </div>
    `).join('');

    itemsEditor.querySelectorAll('.tr-group-ref').forEach((inp) => {
      inp.addEventListener('input', () => {
        const idx = Number(inp.getAttribute('data-idx'));
        if (state.items[idx]) {
          state.items[idx].refNo = inp.value;
          refreshPreview();
        }
      });
    });
    itemsEditor.querySelectorAll('.tr-sub-field').forEach((inp) => {
      inp.addEventListener('input', () => {
        const idx = Number(inp.getAttribute('data-idx'));
        const sub = Number(inp.getAttribute('data-sub'));
        const field = inp.getAttribute('data-field');
        if (state.items[idx]?.subRows?.[sub] && field) {
          state.items[idx].subRows[sub][field] = inp.value;
          refreshPreview();
        }
      });
    });
    itemsEditor.querySelectorAll('.tr-add-desc').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        if (state.items[idx]) {
          if (!Array.isArray(state.items[idx].subRows)) state.items[idx].subRows = [];
          state.items[idx].subRows.push({ description: '', status: 'Gốc', copies: '1', note: '' });
          renderItemsEditor();
          refreshPreview();
        }
      });
    });
    itemsEditor.querySelectorAll('.tr-del-desc').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        const sub = Number(btn.getAttribute('data-sub'));
        if (state.items[idx]?.subRows && state.items[idx].subRows.length > 1) {
          state.items[idx].subRows.splice(sub, 1);
          renderItemsEditor();
          refreshPreview();
        }
      });
    });
    itemsEditor.querySelectorAll('.tr-del-row').forEach((btn) => {
      btn.addEventListener('click', () => {
        const idx = Number(btn.getAttribute('data-idx'));
        state.items.splice(idx, 1);
        renderItemsEditor();
        refreshPreview();
      });
    });
  };

  const bindField = (sel, key) => {
    modal.querySelector(sel)?.addEventListener('input', (e) => {
      state[key] = e.target.value;
      refreshPreview();
    });
  };
  bindField('#tr-issued-by', 'issuedBy');
  bindField('#tr-to-company', 'toCompany');
  bindField('#tr-prepared-by', 'preparedBy');
  bindField('#tr-to-address', 'toAddress');
  modal.querySelector('#tr-issue-date')?.addEventListener('input', (e) => {
    state.issueDate = e.target.value;
    const iso = toIsoDate(state.issueDate);
    if (iso) {
      const yymmdd = `${iso.slice(2, 4)}${iso.slice(5, 7)}${iso.slice(8, 10)}`;
      if (/^\d{6}\./.test(String(state.refNo || '').trim())) {
        state.refNo = String(state.refNo).trim().replace(/^\d{6}\./, `${yymmdd}.`);
      } else if (!state.refNo) {
        state.refNo = formatTransmittalRefNo({
          issueDate: state.issueDate,
          projectCode: state.projectCode,
          partyACode: state.partyACode,
          partyBCode: state.partyBCode,
          seqNo: state.seqNo,
        });
      }
      if (/^\d{6}\./.test(String(contractorSnapshot.refNo || '').trim())) {
        contractorSnapshot.refNo = String(contractorSnapshot.refNo).trim().replace(/^\d{6}\./, `${yymmdd}.`);
      }
      const refInp = modal.querySelector('#tr-ref-no');
      if (refInp) refInp.value = state.refNo;
    }
    refreshPreview();
  });
  modal.querySelector('#tr-recipient-name')?.addEventListener('input', (e) => {
    state.recipientName = e.target.value;
    state.receiverSignName = e.target.value;
    state.receiveDate = String(e.target.value || '').trim() ? (state.receiveDate || state.issueDate || todayIso) : '';
    const signEl = modal.querySelector('#tr-receiver-sign');
    if (signEl) signEl.value = state.receiverSignName;
    refreshPreview();
  });
  bindField('#tr-ref-no', 'refNo');
  bindField('#tr-cc', 'ccText');
  bindField('#tr-sender-sign', 'senderSignName');
  bindField('#tr-receiver-sign', 'receiverSignName');
  bindField('#tr-remarks', 'remarks');

  const wasExistingSubcon = !existing || defaultPartnerRole === 'subcon';
  const subconInitSeq = wasExistingSubcon ? seqNo : computeNextSeqForPartyB(partnerCode, doc.id, allDocs, contracts);
  const subconInitRef = wasExistingSubcon && existing?.refNo
    ? existing.refNo
    : formatTransmittalRefNo({ issueDate, projectCode, partyACode, partyBCode: partnerCode, seqNo: subconInitSeq });

  let contractorSnapshot = {
    partyBCode: partnerCode,
    seqNo: subconInitSeq,
    toCompany: wasExistingSubcon ? (existing?.toCompany || defaultPartnerCompany) : defaultPartnerCompany,
    toAddress: wasExistingSubcon ? (existing?.toAddress ?? defaultPartnerAddress) : defaultPartnerAddress,
    recipientName: defaultPartnerRep,
    refNo: subconInitRef,
  };

  const buildTvgsPrefix = (code) => {
    const d = toIsoDate(state.issueDate) || todayIso;
    const yymmdd = `${d.slice(2, 4)}${d.slice(5, 7)}${d.slice(8, 10)}`;
    const cCode = String(code || defaultTvgsCode || 'ART').trim().toUpperCase();
    return `${yymmdd}.${state.projectCode}.${state.partyACode}.TRN.${cCode}.`;
  };

  const syncTvgsUi = () => {
    const wrap = modal.querySelector('#tr-tvgs-code-wrap');
    const refLabel = modal.querySelector('#tr-ref-label');
    const refInput = modal.querySelector('#tr-ref-no');
    if (wrap) wrap.style.display = state.sendToTvgs ? 'inline-flex' : 'none';
    if (refLabel) refLabel.textContent = state.sendToTvgs ? 'Số BB / Số tham chiếu (nhập thủ công)' : 'Số tham chiếu';
    if (refInput) refInput.placeholder = state.sendToTvgs ? 'Nhập số BB thủ công...' : '';
  };

  modal.querySelectorAll('.tr-partner-role-cb').forEach((cb) => {
    cb.addEventListener('change', () => {
      const role = cb.getAttribute('data-role') || 'subcon';
      // Giữ luôn có 1 đối tượng giao nhận được chọn (radio-like checkboxes)
      modal.querySelectorAll('.tr-partner-role-cb').forEach((other) => {
        other.checked = other === cb;
      });
      state.partnerRole = role;
      state.sendToTvgs = role === 'tvgs';

      if (role === 'tvgs') {
        const tvCode = String(state.tvgsCode || defaultTvgsCode).trim().toUpperCase();
        const seqTvgs = computeNextSeqForPartyB(tvCode, doc.id, allDocs, contracts);
        state.tvgsCode = tvCode;
        state.partyBCode = tvCode;
        state.seqNo = seqTvgs;
        state.toCompany = defaultTvgsName;
        state.toAddress = defaultTvgsAddress;
        state.refNo = `${buildTvgsPrefix(tvCode)}${String(Math.max(1, Number(seqTvgs || 1))).padStart(3, '0')}`;
      } else if (role === 'cdt') {
        const seqCdt = computeNextSeqForPartyB(defaultCdtCode, doc.id, allDocs, contracts);
        state.partyBCode = defaultCdtCode;
        state.seqNo = seqCdt;
        state.toCompany = defaultCdtName;
        state.toAddress = defaultCdtAddress;
        state.refNo = formatTransmittalRefNo({ issueDate: state.issueDate, projectCode: state.projectCode, partyACode: state.partyACode, partyBCode: defaultCdtCode, seqNo: seqCdt });
      } else if (role === 'maincon') {
        const seqMc = computeNextSeqForPartyB(mainconCode, doc.id, allDocs, contracts);
        state.partyBCode = mainconCode;
        state.seqNo = seqMc;
        state.toCompany = defaultIssuedBy;
        state.toAddress = defaultMainconAddress;
        state.refNo = formatTransmittalRefNo({ issueDate: state.issueDate, projectCode: state.projectCode, partyACode: state.partyACode, partyBCode: mainconCode, seqNo: seqMc });
      } else {
        state.partyBCode = contractorSnapshot.partyBCode || partnerCode;
        state.seqNo = contractorSnapshot.seqNo || subconInitSeq;
        state.toCompany = contractorSnapshot.toCompany;
        state.toAddress = contractorSnapshot.toAddress;
        let nextSubRef = contractorSnapshot.refNo || formatTransmittalRefNo({
          issueDate: state.issueDate,
          projectCode: state.projectCode,
          partyACode: state.partyACode,
          partyBCode: state.partyBCode,
          seqNo: state.seqNo,
        });
        const curIso = toIsoDate(state.issueDate);
        if (curIso && /^\d{6}\./.test(String(nextSubRef))) {
          const curYymmdd = `${curIso.slice(2, 4)}${curIso.slice(5, 7)}${curIso.slice(8, 10)}`;
          nextSubRef = String(nextSubRef).replace(/^\d{6}\./, `${curYymmdd}.`);
        }
        state.refNo = nextSubRef;
      }

      const setVal = (sel, v) => {
        const el = modal.querySelector(sel);
        if (el) el.value = v || '';
      };
      setVal('#tr-to-company', state.toCompany);
      setVal('#tr-to-address', state.toAddress);
      setVal('#tr-ref-no', state.refNo);
      setVal('#tr-tvgs-code', state.tvgsCode);
      syncTvgsUi();
      refreshPreview();
      if (role === 'tvgs') modal.querySelector('#tr-ref-no')?.focus();
    });
  });

  modal.querySelector('#tr-tvgs-code')?.addEventListener('input', (e) => {
    const nextCode = String(e.target.value || '').trim().toUpperCase();
    state.tvgsCode = nextCode;
    if (state.sendToTvgs) {
      state.partyBCode = nextCode || defaultTvgsCode;
      const matchedTv = tvgsMapByCode.get(nextCode);
      if (matchedTv) {
        state.toCompany = matchedTv.name;
        state.toAddress = matchedTv.address;
        const cEl = modal.querySelector('#tr-to-company');
        const aEl = modal.querySelector('#tr-to-address');
        if (cEl) cEl.value = state.toCompany;
        if (aEl) aEl.value = state.toAddress;
      }
      const curRef = String(state.refNo || '');
      const m = curRef.match(/^(\d{6}\.[^.]+\.[^.]+\.(?:TRN|TRM)\.)([^.]*)(\..*)$/);
      if (m) {
        state.refNo = `${m[1].replace(/\.TRM\.$/, '.TRN.')}${state.partyBCode}${m[3]}`;
        const refEl = modal.querySelector('#tr-ref-no');
        if (refEl) refEl.value = state.refNo;
      }
      refreshPreview();
    }
  });

  modal.querySelectorAll('.tr-purpose-cb').forEach((cb) => {
    cb.addEventListener('change', () => {
      const k = cb.getAttribute('data-key');
      if (k) state.purposes[k] = Boolean(cb.checked);
      refreshPreview();
    });
  });
  modal.querySelector('#tr-add-row')?.addEventListener('click', () => {
    state.items.push({
      refNo: state.items[0]?.refNo || state.refNo,
      subRows: [{ description: '', status: 'Gốc', copies: '1', note: '' }],
    });
    renderItemsEditor();
    refreshPreview();
  });

  modal.querySelector('#tr-btn-assets')?.addEventListener('click', () => {
    const cur = loadSavedAssets();
    const aModal = document.createElement('div');
    aModal.className = 'modal-overlay';
    aModal.innerHTML = `
      <div class="modal-container" style="max-width:520px; width:92vw; padding:18px;">
        <h3 style="margin:0 0 12px 0; font-size:1rem;"><i class="fa-solid fa-images"></i> Cài đặt Logo Biên bản chuyển giao</h3>
        <div style="display:flex; flex-direction:column; gap:10px; font-size:0.82rem;">
          <div>
            <label class="form-label">Logo Chủ đầu tư (Góc trên trái - VD: VINAENCO)</label>
            <input type="file" id="tr-up-left" accept="image/*" class="form-control">
          </div>
          <div>
            <label class="form-label">Logo Tư vấn (Dưới logo CĐT - VD: ARTELIA)</label>
            <input type="file" id="tr-up-consult" accept="image/*" class="form-control">
          </div>
          <div>
            <label class="form-label">Logo Nhà thầu (Góc phải - VD: VNCN E&amp;C)</label>
            <input type="file" id="tr-up-right" accept="image/*" class="form-control">
          </div>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:14px;">
          <button type="button" class="button button-primary button-sm" id="tr-assets-done">Xong</button>
        </div>
      </div>
    `;
    document.body.appendChild(aModal);
    const readImg = (inpSel, prop) => {
      aModal.querySelector(inpSel)?.addEventListener('change', (ev) => {
        const f = ev.target.files?.[0];
        if (!f) return;
        const r = new FileReader();
        r.onload = () => {
          cur[prop] = r.result;
          saveAssets(cur);
          refreshPreview();
        };
        r.readAsDataURL(f);
      });
    };
    readImg('#tr-up-left', 'leftLogo');
    readImg('#tr-up-consult', 'consultantLogo');
    readImg('#tr-up-right', 'rightLogo');
    aModal.querySelector('#tr-assets-done')?.addEventListener('click', () => aModal.remove());
  });

  const buildWordHtml = () => {
    const qSync = loadQaqcSyncData(project?.id || state.projectCode, contract, state.toCompany);
    const body = buildTransmittalPrintableHtml(state, loadSavedAssets(), qSync);
    return `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"><meta charset='utf-8'><style>body,table,td,th,div,span{font-family:Arial,"Times New Roman",sans-serif;}</style></head><body>${body}</body></html>`;
  };

  const persistSave = async () => {
    const saved = { ...state, updatedAt: new Date().toISOString() };
    const endSeqM = String(saved.refNo || '').trim().match(/\.(\d{3})$/);
    if (endSeqM) saved.seqNo = Number(endSeqM[1]) || saved.seqNo;

    // Nếu tạo mới và số tham chiếu vô tình trùng với 1 phiếu khác đang có cùng nơi nhận -> tự tăng số tiếp theo
    if (!existing && saved.refNo) {
      const refUpper = String(saved.refNo).trim().toUpperCase();
      const isDupRef = (allDocs || []).some(
        (d) => d && d.id !== doc.id && d.transmittalSheet && String(d.transmittalSheet.refNo || '').trim().toUpperCase() === refUpper
      );
      if (isDupRef) {
        const nextSeq = computeNextSeqForPartyB(saved.partyBCode, doc.id, allDocs, contracts);
        saved.seqNo = nextSeq;
        saved.refNo = saved.sendToTvgs
          ? `${buildTvgsPrefix(saved.tvgsCode || defaultTvgsCode)}${String(Math.max(1, Number(nextSeq || 1))).padStart(3, '0')}`
          : formatTransmittalRefNo({
              issueDate: saved.issueDate,
              projectCode: saved.projectCode,
              partyACode: saved.partyACode,
              partyBCode: saved.partyBCode,
              seqNo: nextSeq,
            });
        state.seqNo = nextSeq;
        state.refNo = saved.refNo;
        const refInp = modal.querySelector('#tr-ref-no');
        if (refInp) refInp.value = saved.refNo;
        const badge = modal.querySelector('#tr-header-ref-badge');
        if (badge) badge.textContent = saved.refNo;
      }
    }

    if (doc?.source_doc_id && !saved.sourceDocId) saved.sourceDocId = doc.source_doc_id;
    if (typeof saved.partnerLogo === 'string' && saved.partnerLogo.startsWith('data:') && saved.partnerLogo.length > 512) {
      delete saved.partnerLogo;
    }
    doc.transmittalSheet = saved;
    if (saved.sendToTvgs && saved.tvgsCode && typeof onSyncTvgsCode === 'function') {
      await onSyncTvgsCode(String(saved.tvgsCode).trim().toUpperCase());
    }
    if (typeof onSave === 'function') await onSave(saved, doc);
    showNotify('Đã lưu Biên bản chuyển giao hồ sơ!', 'success');
  };

  modal.querySelector('#tr-btn-save')?.addEventListener('click', async () => {
    const saveBtn = modal.querySelector('#tr-btn-save');
    const oldHtml = saveBtn ? saveBtn.innerHTML : '';
    if (saveBtn) {
      saveBtn.disabled = true;
      saveBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang lưu...';
    }
    try {
      await persistSave();
      if (saveBtn) {
        saveBtn.innerHTML = '<i class="fa-solid fa-check"></i> Đã lưu';
        saveBtn.style.background = '#059669';
        saveBtn.style.borderColor = '#059669';
        setTimeout(() => {
          if (document.body.contains(saveBtn)) {
            saveBtn.disabled = false;
            saveBtn.innerHTML = oldHtml;
            saveBtn.style.background = '';
            saveBtn.style.borderColor = '';
          }
        }, 1800);
      }
    } catch (err) {
      showNotify(`Lỗi khi lưu phiếu: ${err?.message || err}`, 'error');
      if (saveBtn) {
        saveBtn.disabled = false;
        saveBtn.innerHTML = oldHtml;
      }
    }
  });

  modal.querySelector('#tr-btn-print')?.addEventListener('click', () => {
    const qSync = loadQaqcSyncData(project?.id || state.projectCode, contract, state.toCompany);
    const w = window.open('', '_blank', 'width=960,height=780');
    if (!w) { showNotify('Trình duyệt đã chặn popup in.', 'warning'); return; }
    w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(state.refNo || 'Transmittal')}</title><style>@page{size:A4 portrait;margin:12mm 14mm;}body{margin:0;}</style></head><body>${buildTransmittalPrintableHtml(state, loadSavedAssets(), qSync)}</body></html>`);
    w.document.close();
    setTimeout(() => { w.focus(); w.print(); }, 280);
  });

  modal.querySelector('#tr-btn-word')?.addEventListener('click', () => {
    const blob = new Blob(['\ufeff', buildWordHtml()], { type: 'application/msword;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `${(state.refNo || 'Transmittal').replace(/[\\/:*?"<>|]/g, '_')}.doc`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  });

  modal.querySelector('#tr-btn-drive')?.addEventListener('click', async () => {
    await persistSave();
    if (typeof onUploadToDrive === 'function') {
      const fileName = `${(state.refNo || 'Transmittal').replace(/[\\/:*?"<>|]/g, '_')}.doc`;
      const res = await onUploadToDrive({ contract, doc, fileName, wordHtml: buildWordHtml(), transmittal: doc.transmittalSheet });
      if (res?.uploaded) {
        state.driveFileId = res.fileId || 'synced';
        state.drivePath = res.drivePath || '';
        await persistSave();
        window.showToast?.('Đã lưu Biên bản giao nhận lên Google Drive!', 'success');
      } else {
        window.showToast?.('Vui lòng đăng nhập Google Drive trước khi lưu.', 'warning');
      }
    }
  });

  modal.querySelector('#tr-btn-copy-contract')?.addEventListener('click', async () => {
    if (!contractNumber) return;
    try {
      await navigator.clipboard.writeText(contractNumber);
      window.showToast?.(`Đã copy số HĐ: ${contractNumber}`, 'success');
    } catch (_) {}
  });

  const renderScanStatus = () => {
    const box = modal.querySelector('#tr-scan-status');
    if (!box) return;
    box.innerHTML = state.scanFile?.name ? `
      <i class="fa-brands fa-google-drive" style="color:#059669;"></i>
      ${state.scanFile.url
        ? `<a href="${esc(state.scanFile.url)}" target="_blank" style="color:#059669; font-weight:700; text-decoration:underline; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(state.scanFile.drivePath || state.scanFile.name)}">${esc(state.scanFile.name)}</a>`
        : `<span style="color:#059669; font-weight:700; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${esc(state.scanFile.name)}</span>`}
      <button type="button" id="tr-clear-scan" title="Xóa bản scan đính kèm" style="background:none; border:none; padding:0 4px; cursor:pointer; color:var(--danger); font-weight:700;">&times;</button>
    ` : `<span style="font-size:0.72rem; color:var(--text-muted);">Chưa đính kèm bản scan</span>`;
    box.querySelector('#tr-clear-scan')?.addEventListener('click', async () => {
      delete state.scanFile;
      await persistSave();
      renderScanStatus();
    });
  };

  modal.querySelector('#tr-clear-scan')?.addEventListener('click', async () => {
    delete state.scanFile;
    await persistSave();
    renderScanStatus();
  });

  modal.querySelector('#tr-file-scan')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    if (!file) return;
    if (typeof onUploadToDrive !== 'function') {
      window.showToast?.('Chức năng lưu Drive chưa sẵn sàng.', 'warning');
      return;
    }
    try {
      window.showToast?.(`Đang tải bản scan "${file.name}" lên Google Drive...`, 'info');
      const extMatch = String(file.name || '').match(/(\.[a-z0-9]+)$/i);
      const ext = extMatch ? extMatch[1] : '.pdf';
      const driveName = `${(state.refNo || 'Transmittal').replace(/[\\/:*?"<>|]/g, '_')}_Scan${ext}`;
      const res = await onUploadToDrive({
        contract,
        doc,
        fileName: driveName,
        blob: file,
        mimeType: file.type || 'application/octet-stream',
        transmittal: doc.transmittalSheet,
      });
      if (!res?.uploaded) {
        window.showToast?.('Vui lòng đăng nhập Google Drive trước khi đính kèm bản scan.', 'warning');
        return;
      }
      state.scanFile = {
        name: file.name,
        driveName,
        fileId: res.fileId || '',
        url: res.webViewLink || '',
        drivePath: res.drivePath || '',
        uploadedAt: new Date().toISOString(),
      };
      await persistSave();
      renderScanStatus();
      window.showToast?.(`Đã đính kèm bản scan "${file.name}" lên Drive!`, 'success');
    } catch (err) {
      window.showToast?.(`Lỗi upload bản scan: ${err?.message || err}`, 'error');
    }
  });

  modal.querySelector('#tr-btn-close')?.addEventListener('click', () => modal.remove());

  renderItemsEditor();
  refreshPreview();
}

export function openTransmittalManagerModal({
  selectedDoc,
  selectedContract,
  project,
  allDocs = [],
  contracts = [],
  onSaveDoc,
  onDeleteTransmittal,
  onEnsureHsclFolders,
  onUploadToDrive,
  onSyncTvgsCode,
}) {
  document.getElementById('tr-manager-modal')?.remove();
  const modal = document.createElement('div');
  modal.id = 'tr-manager-modal';
  modal.className = 'modal-overlay';
  document.body.appendChild(modal);

  const ctrMap = new Map((contracts || []).map((c) => [c.id, c]));
  const filter = { q: '', contractor: '' };

  const getAllEntries = () => {
    return (allDocs || [])
      .filter((d) => d && d.transmittalSheet)
      .map((d) => {
        const c = ctrMap.get(d.contract_id) || null;
        const tr = d.transmittalSheet;
        const partyB = tr.partyBCode || extractShortCode(c, 'b');
        return { doc: d, contract: c, tr, partyB, partyBName: c?.company_b || partyB };
      })
      .sort((a, b) => String(b.tr.updatedAt || b.tr.issueDate || '').localeCompare(String(a.tr.updatedAt || a.tr.issueDate || '')));
  };

  const renderManager = () => {
    const entries = getAllEntries();
    const partyOptions = Array.from(new Set(entries.map((e) => e.partyB).filter(Boolean))).sort();
    const filtered = entries.filter((e) => {
      if (filter.contractor && e.partyB !== filter.contractor) return false;
      if (filter.q) {
        const normItems = normalizeTransmittalItems(e.tr.items);
        const itemTexts = normItems.map((g) => `${g.refNo || ''} ${g.subRows.map((s) => s.description || '').join(' ')}`).join(' ');
        const hay = `${e.tr.refNo || ''} ${e.partyB} ${e.partyBName} ${e.tr.toCompany || ''} ${itemTexts}`.toLowerCase();
        if (!hay.includes(filter.q.toLowerCase())) return false;
      }
      return true;
    });

    const usableContracts = (contracts || []).filter((c) => !c.is_cpb && c.contract_type !== 'CPB');

    modal.innerHTML = `
      <div class="modal-container" style="width:95vw; max-width:1160px; max-height:90vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:14px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; background:var(--bg-card);">
          <div>
            <h3 style="margin:0; font-size:1.05rem;"><i class="fa-solid fa-paper-plane" style="color:#0284c7;"></i> Quản lý Phiếu giao nhận hồ sơ (Transmittals)</h3>
            <div style="font-size:0.78rem; color:var(--text-muted); margin-top:2px;">Tổng hợp tất cả Biên bản chuyển giao hồ sơ theo từng nhà thầu &amp; lưu trữ trong thư mục <code>HSCL</code></div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            ${typeof onEnsureHsclFolders === 'function' ? `
              <button type="button" id="trm-btn-ensure-folders" class="button button-outline button-sm" title="Tạo cây thư mục HSCL chuẩn trên Drive cho HĐ đang chọn">
                <i class="fa-brands fa-google-drive" style="color:#2563eb;"></i> Tạo thư mục HSCL
              </button>
            ` : ''}
            <button type="button" id="trm-btn-new-tvgs" class="button button-outline button-sm" style="border-color:#0284c7; color:#0284c7;" title="Lập nhanh Biên bản chuyển giao giữa Tổng thầu và Tư vấn giám sát (TVGS)">
              <i class="fa-solid fa-user-tie"></i> + BB Tổng thầu ↔ TVGS
            </button>
            <button type="button" id="trm-btn-new" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Tạo Phiếu giao nhận mới
            </button>
            <button type="button" id="trm-btn-close" class="button button-outline button-sm">Đóng</button>
          </div>
        </div>

        <div style="padding:10px 18px; border-bottom:1px solid var(--border-color); display:flex; flex-wrap:wrap; gap:10px; align-items:center; background:var(--bg-card-subtle);">
          <input type="text" id="trm-filter-q" class="form-control" value="${esc(filter.q)}" placeholder="Tìm theo Số tham chiếu, mô tả hồ sơ, nơi nhận..." style="flex:1; min-width:240px;">
          <select id="trm-filter-ctr" class="form-control" style="width:200px;">
            <option value="">Tất cả nhà thầu (${entries.length})</option>
            ${partyOptions.map((p) => `<option value="${esc(p)}" ${filter.contractor === p ? 'selected' : ''}>Nhà thầu: ${esc(p)}</option>`).join('')}
          </select>
          <select id="trm-new-contract" class="form-control" style="width:260px;" title="Chọn Hợp đồng để tạo phiếu mới">
            ${usableContracts.map((c) => {
              const label = `${c.contract_no || c.id} — ${c.company_b || c.company_a || ''}`;
              return `<option value="${esc(c.id)}" ${selectedContract?.id === c.id ? 'selected' : ''}>${esc(label)}</option>`;
            }).join('')}
          </select>
        </div>

        <div style="flex:1; overflow:auto; padding:0;">
          <table class="data-table" style="width:100%; border-collapse:collapse; font-size:0.82rem;">
            <thead>
              <tr>
                <th style="width:42px; text-align:center;">STT</th>
                <th style="width:200px;">Số tham chiếu</th>
                <th style="width:160px;">Hợp đồng / Bên B</th>
                <th>Nội dung chuyển giao</th>
                <th style="width:130px;">Gửi tới / Người nhận</th>
                <th style="width:96px; text-align:center;">Ban hành</th>
                <th style="width:165px; text-align:right;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${filtered.length === 0 ? `
                <tr><td colspan="7" style="text-align:center; padding:36px; color:var(--text-muted);">
                  Chưa có Phiếu giao nhận hồ sơ nào. Bấm <strong>+ Tạo Phiếu giao nhận mới</strong> để lập phiếu cho hồ sơ đang chọn.
                </td></tr>
              ` : filtered.map((e, i) => `
                <tr>
                  <td style="text-align:center; font-weight:700;">${i + 1}</td>
                  <td class="font-mono" style="font-weight:700; color:#0284c7;">${esc(e.tr.refNo || '—')}</td>
                  <td>
                    <strong>${esc(e.partyB)}</strong>
                    <div style="font-size:0.72rem; color:var(--text-muted);">${esc(e.contract?.contract_no || '')}</div>
                  </td>
                  <td>
                    ${(() => {
                      const normItems = normalizeTransmittalItems(e.tr.items);
                      const refList = Array.from(new Set(normItems.map((g) => String(g.refNo || '').trim()).filter(Boolean)));
                      const displayRefs = refList.length > 0
                        ? refList
                        : [e.tr.items?.[0]?.subRows?.[0]?.description || e.tr.items?.[0]?.description || e.doc.title || e.doc.name || '—'];
                      const subCount = normItems.reduce((s, g) => s + g.subRows.length, 0);
                      return `
                        <div style="font-weight:600; display:flex; flex-direction:column; gap:2px;">
                          ${displayRefs.map((r) => `<div>${esc(r)}</div>`).join('')}
                        </div>
                        <div style="font-size:0.72rem; color:var(--text-muted); margin-top:2px;">${subCount} mục hồ sơ
                          ${e.tr.scanFile?.name ? ` · <a href="${esc(e.tr.scanFile.url || '#')}" target="_blank" style="color:#059669; font-weight:700; text-decoration:underline;" title="${esc(e.tr.scanFile.name)}"><i class="fa-solid fa-paperclip"></i> Bản scan</a>` : ''}
                        </div>
                      `;
                    })()}
                  </td>
                  <td>
                    ${(() => {
                      const refTargetM = String(e.tr.refNo || '').match(/\.(?:TRN|TRM)\.([A-Z0-9_-]+)\.\d{3}$/i);
                      const toCode = String(e.tr.partyBCode || (refTargetM ? refTargetM[1] : '') || e.partyB || e.tr.toCompany || '—').toUpperCase();
                      return `<div style="font-weight:700;" title="${esc(e.tr.toCompany || '')}">${esc(toCode)}</div>`;
                    })()}
                    <div style="font-size:0.72rem; color:var(--text-muted);">${esc(e.tr.recipientName || '')}</div>
                  </td>
                  <td style="text-align:center;">${esc(fmtDateVN(e.tr.issueDate))}</td>
                  <td style="text-align:right; white-space:nowrap;">
                    <label class="button button-outline button-sm" style="margin:0; cursor:pointer; color:#059669; border-color:#a7f3d0;" title="Đính kèm bản scan lên Drive">
                      <i class="fa-solid fa-paperclip"></i>
                      <input type="file" class="trm-scan-input" data-doc-id="${esc(e.doc.id)}" accept=".pdf,image/*,.doc,.docx" style="display:none;">
                    </label>
                    <button type="button" class="button button-outline button-sm trm-edit" data-doc-id="${esc(e.doc.id)}" title="Mở / Sửa phiếu"><i class="fa-solid fa-pen-to-square"></i></button>
                    <button type="button" class="button button-outline button-sm trm-print" data-doc-id="${esc(e.doc.id)}" style="color:#dc2626;" title="Xuất PDF / In"><i class="fa-solid fa-file-pdf"></i></button>
                    <button type="button" class="button button-outline button-sm trm-word" data-doc-id="${esc(e.doc.id)}" style="color:#0284c7;" title="Tải Word"><i class="fa-solid fa-file-word"></i></button>
                    <button type="button" class="button button-outline button-sm trm-del" data-doc-id="${esc(e.doc.id)}" style="color:var(--danger);" title="Xóa phiếu"><i class="fa-solid fa-trash"></i></button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    modal.querySelector('#trm-btn-close')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#trm-filter-q')?.addEventListener('input', (ev) => {
      filter.q = ev.target.value;
      renderManager();
      const el = document.getElementById('trm-filter-q');
      if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
    });
    modal.querySelector('#trm-filter-ctr')?.addEventListener('change', (ev) => {
      filter.contractor = ev.target.value;
      renderManager();
    });

    const getChosenContract = () => {
      const cid = modal.querySelector('#trm-new-contract')?.value;
      return usableContracts.find((c) => c.id === cid) || selectedContract || usableContracts[0] || null;
    };

    modal.querySelector('#trm-btn-ensure-folders')?.addEventListener('click', async () => {
      const c = getChosenContract();
      if (c && typeof onEnsureHsclFolders === 'function') await onEnsureHsclFolders(c);
    });

    const openEditorFor = (targetDoc, targetContract, isNewDoc = false, initialPartnerRole = '') => {
      if (isNewDoc && selectedDoc && (!targetContract || selectedDoc.contract_id === targetContract.id)) {
        targetDoc.source_doc_id = selectedDoc.id;
      }
      openTransmittalModal({
        doc: targetDoc,
        contract: targetContract,
        project,
        allDocs,
        contracts,
        initialPartnerRole,
        onSave: async (savedTr, savedDoc) => {
          if (typeof onSaveDoc === 'function') await onSaveDoc(savedDoc, isNewDoc);
          renderManager();
        },
        onUploadToDrive,
        onSyncTvgsCode,
      });
    };

    const createNewTransmittalDoc = (c, titlePrefix = 'Biên bản chuyển giao hồ sơ') => ({
      id: `DOC-${Date.now()}-TRM`,
      contract_id: c?.id || '',
      project_id: project?.id || c?.project_id || '',
      category: 'Other',
      other_doctype: 'TRM',
      title: `${titlePrefix} - ${c?.company_b || c?.contract_no || ''}`,
      status: 'Approved',
      start_date: new Date().toISOString().slice(0, 10),
    });

    modal.querySelector('#trm-btn-new-tvgs')?.addEventListener('click', () => {
      const c = getChosenContract();
      const newDoc = createNewTransmittalDoc(c, 'Biên bản chuyển giao Tổng thầu - TVGS');
      openEditorFor(newDoc, c, true, 'tvgs');
    });

    modal.querySelector('#trm-btn-new')?.addEventListener('click', () => {
      const c = getChosenContract();
      if (selectedDoc && (!c || selectedDoc.contract_id === c.id) && !selectedDoc.transmittalSheet) {
        openEditorFor(selectedDoc, c || selectedContract, false);
        return;
      }
      const newDoc = createNewTransmittalDoc(c);
      openEditorFor(newDoc, c, true);
    });

    modal.querySelectorAll('.trm-scan-input').forEach((inp) => {
      inp.addEventListener('change', async (ev) => {
        const file = ev.target.files?.[0];
        if (!file) return;
        const d = (allDocs || []).find((x) => x.id === inp.getAttribute('data-doc-id'));
        if (!d?.transmittalSheet) return;
        if (typeof onUploadToDrive !== 'function') {
          window.showToast?.('Chức năng lưu Drive chưa sẵn sàng.', 'warning');
          return;
        }
        const c = ctrMap.get(d.contract_id) || selectedContract || null;
        try {
          window.showToast?.(`Đang tải bản scan "${file.name}" lên Google Drive...`, 'info');
          const extMatch = String(file.name || '').match(/(\.[a-z0-9]+)$/i);
          const ext = extMatch ? extMatch[1] : '.pdf';
          const driveName = `${(d.transmittalSheet.refNo || 'Transmittal').replace(/[\\/:*?"<>|]/g, '_')}_Scan${ext}`;
          const res = await onUploadToDrive({
            contract: c,
            doc: d,
            fileName: driveName,
            blob: file,
            mimeType: file.type || 'application/octet-stream',
            transmittal: d.transmittalSheet,
          });
          if (!res?.uploaded) {
            window.showToast?.('Vui lòng đăng nhập Google Drive trước khi đính kèm bản scan.', 'warning');
            return;
          }
          d.transmittalSheet.scanFile = {
            name: file.name,
            driveName,
            fileId: res.fileId || '',
            url: res.webViewLink || '',
            drivePath: res.drivePath || '',
            uploadedAt: new Date().toISOString(),
          };
          if (typeof onSaveDoc === 'function') await onSaveDoc(d, false);
          window.showToast?.(`Đã đính kèm bản scan "${file.name}" lên Drive!`, 'success');
          renderManager();
        } catch (err) {
          window.showToast?.(`Lỗi upload bản scan: ${err?.message || err}`, 'error');
        }
      });
    });

    modal.querySelectorAll('.trm-edit').forEach((btn) => {
      btn.addEventListener('click', () => {
        const did = btn.getAttribute('data-doc-id');
        const d = (allDocs || []).find((x) => x.id === did);
        if (d) openEditorFor(d, ctrMap.get(d.contract_id) || null, false);
      });
    });

    modal.querySelectorAll('.trm-print').forEach((btn) => {
      btn.addEventListener('click', () => {
        const did = btn.getAttribute('data-doc-id');
        const d = (allDocs || []).find((x) => x.id === did);
        if (!d?.transmittalSheet) return;
        const c = ctrMap.get(d.contract_id) || null;
        const qSync = loadQaqcSyncData(project?.id || d.transmittalSheet.projectCode, c, d.transmittalSheet.toCompany);
        const w = window.open('', '_blank', 'width=960,height=780');
        if (!w) return;
        w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>${esc(d.transmittalSheet.refNo || 'Transmittal')}</title><style>@page{size:A4 portrait;margin:12mm 14mm;}body{margin:0;}</style></head><body>${buildTransmittalPrintableHtml(d.transmittalSheet, loadSavedAssets(), qSync)}</body></html>`);
        w.document.close();
        setTimeout(() => { w.focus(); w.print(); }, 280);
      });
    });

    modal.querySelectorAll('.trm-word').forEach((btn) => {
      btn.addEventListener('click', () => {
        const did = btn.getAttribute('data-doc-id');
        const d = (allDocs || []).find((x) => x.id === did);
        if (!d?.transmittalSheet) return;
        const c = ctrMap.get(d.contract_id) || null;
        const qSync = loadQaqcSyncData(project?.id || d.transmittalSheet.projectCode, c, d.transmittalSheet.toCompany);
        const body = buildTransmittalPrintableHtml(d.transmittalSheet, loadSavedAssets(), qSync);
        const html = `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"><meta charset='utf-8'><style>body,table,td,th,div,span{font-family:Arial,"Times New Roman",sans-serif;}</style></head><body>${body}</body></html>`;
        const blob = new Blob(['\ufeff', html], { type: 'application/msword;charset=utf-8' });
        const url = URL.createObjectURL(blob);
        const a = document.createElement('a');
        a.href = url;
        a.download = `${(d.transmittalSheet.refNo || 'Transmittal').replace(/[\\/:*?"<>|]/g, '_')}.doc`;
        a.click();
        setTimeout(() => URL.revokeObjectURL(url), 1000);
      });
    });

    modal.querySelectorAll('.trm-del').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const did = btn.getAttribute('data-doc-id');
        const d = (allDocs || []).find((x) => x.id === did);
        if (!d) return;
        const refLabel = d.transmittalSheet?.refNo || d.doc_no || d.title || '';
        if (!confirm(`Xóa Phiếu giao nhận "${refLabel}"?`)) return;

        // Cập nhật giao diện ngay lập tức để không bị cảm giác đơ khi chờ đồng bộ Drive
        const backupSheet = d.transmittalSheet;
        delete d.transmittalSheet;
        renderManager();

        if (typeof onDeleteTransmittal === 'function') {
          try {
            await onDeleteTransmittal(d);
          } catch (err) {
            d.transmittalSheet = backupSheet;
            renderManager();
            showNotify(`Lỗi khi xóa phiếu: ${err.message}`, 'error');
          }
        }
      });
    });
  };

  renderManager();
}
