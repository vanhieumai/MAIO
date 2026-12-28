/**
 * MAIO CPMS — Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)
 * Tự động nạp dữ liệu từ hồ sơ, hợp đồng và sinh Số tham chiếu chuẩn:
 *   YYMMDD.MaDuAn.MaBenA.CMT.MaBenB.STT (STT tăng dần theo từng Bên B)
 */

const STORAGE_ASSETS_KEY = 'maio_comment_sheet_assets_v1';

function showNotify(msg, type = 'info') {
  if (typeof window.showToast === 'function') {
    window.showToast(msg, type);
    return;
  }
  const old = document.getElementById('maio-cs-toast');
  if (old) old.remove();
  const el = document.createElement('div');
  el.id = 'maio-cs-toast';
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

function addDaysIso(iso, days) {
  if (!iso) return '';
  const d = new Date(`${iso}T00:00:00`);
  if (Number.isNaN(d.getTime())) return '';
  d.setDate(d.getDate() + Number(days || 0));
  return d.toISOString().slice(0, 10);
}

function loadSavedAssets() {
  try {
    const raw = localStorage.getItem(STORAGE_ASSETS_KEY);
    return raw ? JSON.parse(raw) : {};
  } catch (_) {
    return {};
  }
}

function saveAssets(assets) {
  try {
    localStorage.setItem(STORAGE_ASSETS_KEY, JSON.stringify(assets || {}));
  } catch (_) {}
}

function compressImageFile(file, maxW = 320, maxH = 130) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const rawW = img.width || maxW;
        const rawH = img.height || maxH;
        const tmpCanvas = document.createElement('canvas');
        tmpCanvas.width = rawW;
        tmpCanvas.height = rawH;
        const tmpCtx = tmpCanvas.getContext('2d');
        tmpCtx.drawImage(img, 0, 0, rawW, rawH);

        // Tự động cắt viền trắng / trong suốt thừa để logo hiển thị vừa khít và sắc nét
        let minX = rawW;
        let minY = rawH;
        let maxX = -1;
        let maxY = -1;
        try {
          const { data } = tmpCtx.getImageData(0, 0, rawW, rawH);
          for (let y = 0; y < rawH; y++) {
            for (let x = 0; x < rawW; x++) {
              const i = (y * rawW + x) * 4;
              const a = data[i + 3];
              const isWhite = data[i] > 245 && data[i + 1] > 245 && data[i + 2] > 245;
              if (a > 15 && !isWhite) {
                if (x < minX) minX = x;
                if (x > maxX) maxX = x;
                if (y < minY) minY = y;
                if (y > maxY) maxY = y;
              }
            }
          }
        } catch (_) {}

        const sx = maxX >= minX ? minX : 0;
        const sy = maxY >= minY ? minY : 0;
        const sw = maxX >= minX ? (maxX - minX + 1) : rawW;
        const sh = maxY >= minY ? (maxY - minY + 1) : rawH;

        const ratio = Math.min(maxW / sw, maxH / sh, 1);
        const w = Math.max(1, Math.round(sw * ratio));
        const h = Math.max(1, Math.round(sh * ratio));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(tmpCanvas, sx, sy, sw, sh, 0, 0, w, h);
        resolve(canvas.toDataURL('image/png'));
      };
      img.onerror = () => reject(new Error('Không đọc được tệp ảnh'));
      img.src = reader.result;
    };
    reader.onerror = () => reject(new Error('Lỗi đọc tệp'));
    reader.readAsDataURL(file);
  });
}

function extractShortCode(contract, side = 'b') {
  if (!contract) return side === 'a' ? 'EC' : 'NT';
  const explicit = side === 'a'
    ? (contract.code_a || contract.short_name_a)
    : (contract.code_b || contract.short_name_b);
  if (explicit && String(explicit).trim()) return String(explicit).trim().toUpperCase();

  const cNo = String(contract.contract_no || contract.contractNo || contract.id || '').trim();
  const dashMatch = cNo.match(/([A-Z0-9]{2,6})-([A-Z0-9]{2,8})$/i);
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
  let maxSeq = 0;
  (allDocs || []).forEach((d) => {
    if (!d || d.id === currentDocId || !d.commentSheet) return;
    const cs = d.commentSheet;
    const c = ctrMap.get(d.contract_id);
    const dPartyB = cs.partyBCode || extractShortCode(c, 'b');
    if (String(dPartyB).toUpperCase() === String(partyBCode).toUpperCase()) {
      const m = String(cs.refNo || '').match(/\.(\d{3})$/);
      const num = Number(cs.seqNo || (m ? m[1] : 0)) || 0;
      if (num > maxSeq) maxSeq = num;
    }
  });
  return maxSeq + 1;
}

function formatRefNo({ issueDate, projectCode, partyACode, partyBCode, seqNo }) {
  const d = toIsoDate(issueDate) || new Date().toISOString().slice(0, 10);
  const yymmdd = `${d.slice(2, 4)}${d.slice(5, 7)}${d.slice(8, 10)}`;
  const seqStr = String(Math.max(1, Number(seqNo || 1))).padStart(3, '0');
  return `${yymmdd}.${(projectCode || 'CHC1').toUpperCase()}.${(partyACode || 'EC').toUpperCase()}.CMT.${(partyBCode || 'NT').toUpperCase()}.${seqStr}`;
}

export function buildCommentSheetPrintableHtml(cs, assets) {
  const subs = Array.isArray(cs.submissions) ? cs.submissions : [];
  const comments = Array.isArray(cs.comments) ? cs.comments : [];

  const leftLogoHtml = assets.leftLogo
    ? `<img src="${assets.leftLogo}" style="max-height:54px; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="font-weight:800; font-size:15px; color:#0284c7; letter-spacing:0.5px;">VINAENCO</div>`;

  const rightLogoHtml = assets.rightLogo
    ? `<img src="${assets.rightLogo}" style="max-height:54px; max-width:136px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : `<div style="display:inline-flex; font-weight:800; font-size:14px; border:1px solid #94a3b8;"><span style="background:#7f8c8d; color:#fff; padding:6px 8px;">VNCN</span><span style="background:#e67e22; color:#fff; padding:6px 8px;">E&amp;C</span></div>`;

  const sigHtml = assets.picSignature
    ? `<img src="${assets.picSignature}" style="max-height:48px; max-width:140px; width:auto; height:auto; object-fit:contain; display:block; margin:0 auto;">`
    : '';

  return `
    <div style="font-family: 'Segoe UI', Tahoma, Arial, sans-serif; color:#111827; font-size:11.5px; line-height:1.4; position:relative;">
      <table style="width:100%; border-collapse:collapse; margin-bottom:10px;">
        <tr>
          <td rowspan="2" style="width:22%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:8px;">${leftLogoHtml}</td>
          <td style="width:56%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px 8px; font-weight:700; font-size:12px;">
            <div>${esc(cs.projectTitle || 'WESTLAKE RESIDENTIAL PROJECT')}</div>
            <div style="font-size:11px; margin-top:2px;">${esc(cs.projectAddress || 'Phu Thuong, Xuan La, Tay Ho, Hanoi')}</div>
          </td>
          <td rowspan="2" style="width:22%; border:1px solid #334155; text-align:center; vertical-align:middle; padding:8px;">${rightLogoHtml}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px; font-weight:700; font-size:14px; letter-spacing:0.4px;">
            BẢN NHẬN XÉT
          </td>
        </tr>
      </table>

      <table style="width:100%; border-collapse:collapse; margin-bottom:12px;">
        <tr>
          <td style="width:16%; border:1px solid #334155; padding:6px 8px; color:#0284c7; font-style:italic;">Phụ trách</td>
          <td style="width:34%; border:1px solid #334155; padding:6px 8px; font-weight:600;">${esc(cs.picName || '')}</td>
          <td style="width:18%; border:1px solid #334155; padding:6px 8px; color:#0284c7; font-style:italic;">Gửi tới</td>
          <td style="width:32%; border:1px solid #334155; padding:6px 8px; white-space:pre-line;">${esc(cs.sendTo || '')}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:12px 8px; color:#0284c7; font-style:italic;">Chữ ký</td>
          <td style="border:1px solid #334155; padding:4px 8px; text-align:center; vertical-align:middle; height:52px;">${sigHtml}</td>
          <td style="border:1px solid #334155; padding:12px 8px; color:#0284c7; font-style:italic;">Chữ ký</td>
          <td style="border:1px solid #334155; padding:4px 8px; height:52px;"></td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:6px 8px; color:#0284c7; font-style:italic;">Ngày ban hành</td>
          <td style="border:1px solid #334155; padding:6px 8px;">${esc(fmtDateVN(cs.issueDate))}</td>
          <td style="border:1px solid #334155; padding:6px 8px; color:#0284c7; font-style:italic;">Ngày yêu cầu phản hồi:</td>
          <td style="border:1px solid #334155; padding:6px 8px;">${esc(fmtDateVN(cs.replyDueDate))}</td>
        </tr>
        <tr>
          <td style="border:1px solid #334155; padding:6px 8px; color:#0284c7; font-style:italic;">Số tham chiếu:</td>
          <td style="border:1px solid #334155; padding:6px 8px; font-weight:600;">${esc(cs.refNo || '')}</td>
          <td style="border:1px solid #334155; padding:6px 8px;"></td>
          <td style="border:1px solid #334155; padding:6px 8px;"></td>
        </tr>
      </table>

      <div style="font-weight:700; font-size:11.5px; text-transform:uppercase; margin:10px 0 6px;">
        DANH SÁCH CÁC ĐỆ TRÌNH TỪ NHÀ THẦU ĐỂ ĐƯỢC XEM XÉT VÀ CÓ Ý KIẾN:
      </div>
      <table style="width:100%; border-collapse:collapse; margin-bottom:12px;">
        <thead>
          <tr style="background:#f8fafc;">
            <th style="width:7%; border:1px solid #334155; padding:6px; text-align:center;">No.</th>
            <th style="width:55%; border:1px solid #334155; padding:6px; text-align:left;">Tiêu đề/ mã hồ sơ/ mô tả ngắn gọn về hồ sơ đệ trình</th>
            <th style="width:18%; border:1px solid #334155; padding:6px; text-align:center;">Bên gửi</th>
            <th style="width:20%; border:1px solid #334155; padding:6px; text-align:center;">Ngày gửi/ nhận</th>
          </tr>
        </thead>
        <tbody>
          ${subs.map((s, idx) => `
            <tr>
              <td style="border:1px solid #334155; padding:6px; text-align:center;">${idx + 1}</td>
              <td style="border:1px solid #334155; padding:6px;">${esc(s.title || '')}</td>
              <td style="border:1px solid #334155; padding:6px; text-align:center;">${esc(s.sender || '')}</td>
              <td style="border:1px solid #334155; padding:6px; text-align:center;">${esc(fmtDateVN(s.date))}</td>
            </tr>
          `).join('')}
        </tbody>
      </table>

      <div style="font-weight:700; font-size:11.5px; text-transform:uppercase; margin:10px 0 6px;">
        PHẦN XEM XÉT VÀ NHẬN XÉT CỦA ${esc(cs.reviewerUnit || 'VNCN E&C')}:
      </div>
      <table style="width:100%; border-collapse:collapse; margin-bottom:10px;">
        <thead>
          <tr style="background:#f8fafc;">
            <th style="width:7%; border:1px solid #334155; padding:6px; text-align:center;">No.</th>
            <th style="width:55%; border:1px solid #334155; padding:6px; text-align:center;">Các ý kiến nhận xét</th>
            <th style="width:20%; border:1px solid #334155; padding:6px; text-align:center;">Phản hồi của<br>Nhà thầu</th>
            <th style="width:18%; border:1px solid #334155; padding:6px; text-align:center;">Đánh giá của<br>${esc(cs.reviewerUnit || 'VNCN E&C')}</th>
          </tr>
        </thead>
        <tbody>
          ${comments.map((c, idx) => `
            <tr>
              <td style="border:1px solid #334155; padding:8px 6px; text-align:center; vertical-align:middle;">${idx + 1}</td>
              <td style="border:1px solid #334155; padding:8px; white-space:pre-line; vertical-align:top;">${esc(c.comment || '')}</td>
              <td style="border:1px solid #334155; padding:8px; white-space:pre-line; vertical-align:top;">${esc(c.contractorReply || '')}</td>
              <td style="border:1px solid #334155; padding:8px; text-align:center; vertical-align:middle; font-weight:600;">${esc(c.evaluation || '')}</td>
            </tr>
          `).join('')}
          <tr>
            <td colspan="2" style="border:1px solid #334155; padding:7px 8px; font-weight:700;">
              KẾT LUẬN VÀ CÁC KHUYẾN NGHỊ${cs.conclusion ? `: <span style="font-weight:400;">${esc(cs.conclusion)}</span>` : ''}
            </td>
            <td style="border:1px solid #334155; padding:7px 8px;"></td>
            <td style="border:1px solid #334155; padding:7px 8px; text-align:center; font-weight:700;">${esc(cs.conclusionStatus || '')}</td>
          </tr>
        </tbody>
      </table>

      <div style="font-size:10.5px; line-height:1.45; margin-top:8px;">
        Lưu ý: Bất cứ phần xem xét hay nhận xét nào từ phía đại diện của ${esc(cs.reviewerUnit || 'VNCN E&C')} cũng không giúp làm giảm thiểu hay giảm bớt trách nhiệm của Nhà thầu cũng như là không làm giảm bớt nghĩa vụ phải đảm bảo là những đệ trình này tuân thủ theo đúng hợp đồng với các yêu cầu của luật pháp và chính quyền địa phương.
      </div>

      <div class="cs-sheet-footer" style="display:flex; justify-content:space-between; align-items:center; font-size:10.5px; margin-top:26px; padding-top:8px; color:#334155;">
        <span>${esc(cs.footerLeft || 'CHC1 – Comment Sheet')}</span>
        <span>Bản nhận xét - ${esc(cs.refNo || '')}</span>
        <span>1/1</span>
      </div>
    </div>
  `;
}

export function openCommentSheetModal({ doc, contract, project, receivedDate = '', allDocs = [], contracts = [], onSaveDoc, onUploadScan }) {
  document.getElementById('cpms-comment-sheet-modal')?.remove();
  const assets = loadSavedAssets();
  const todayIso = new Date().toISOString().slice(0, 10);
  const recDateIso = toIsoDate(receivedDate || doc?.submission_date || doc?.received_date || doc?.processed_date || '') || todayIso;

  const projectCode = String(project?.code || project?.id || 'CHC1').trim().toUpperCase();
  const partyACode = extractShortCode(contract, 'a');
  const partyBCode = extractShortCode(contract, 'b');
  const partyBFull = String(contract?.company_b || contract?.company_a || '').trim();
  const contractNumber = String(contract?.contract_no || contract?.contract_number || contract?.code || doc?.contract_no || '').trim();
  const contractScope = String(contract?.scope_of_work || contract?.scope || doc?.scope || '').trim();
  const docDisplayCode = String(doc?.doc_no || doc?.id || '').trim();

  const buildStandardSubmissionTitle = () => {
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
    const baseLabel = typeTitleMap[dtype];
    if (!baseLabel) return String(doc?.title || doc?.name || doc?.doc_no || 'Hồ sơ đệ trình').trim();

    const seqMatch = String(doc?.doc_no || '').match(/(\d+)\s*$/);
    const seqStr = seqMatch ? String(Number(seqMatch[1])).padStart(2, '0') : '';
    const withSeq = seqStr ? `${baseLabel} đợt ${seqStr}` : baseLabel;

    if (!contractNumber) return withSeq;
    const appM = contractNumber.match(/^APP[\s\-_]*(\d+)$/i);
    const ctrText = appM ? `Phụ lục hợp đồng số ${Number(appM[1])}` : `Hợp đồng số ${contractNumber}`;
    return `${withSeq} - ${ctrText}`;
  };

  const docDisplayTitle = buildStandardSubmissionTitle();

  const saved = doc?.commentSheet && typeof doc.commentSheet === 'object' ? doc.commentSheet : null;
  const seqNo = saved?.seqNo || computeNextSeqForPartyB(partyBCode, doc?.id, allDocs, contracts);

  const cs = saved ? JSON.parse(JSON.stringify(saved)) : {
    projectTitle: String(project?.name || 'WESTLAKE RESIDENTIAL PROJECT').toUpperCase(),
    projectAddress: project?.location || 'Phu Thuong, Xuan La, Tay Ho, Hanoi',
    picName: assets.defaultPicName || 'Mai Văn Hiếu',
    repName: '',
    companyName: partyBFull || '',
    contractNumber,
    sendTo: partyBFull || '',
    issueDate: todayIso,
    replyDueDate: addDaysIso(todayIso, 7),
    projectCode,
    partyACode,
    partyBCode,
    seqNo,
    refNo: formatRefNo({ issueDate: todayIso, projectCode, partyACode, partyBCode, seqNo }),
    reviewerUnit: 'VNCN E&C',
    footerLeft: `${projectCode} – Comment Sheet`,
    submissions: [
      {
        title: docDisplayTitle,
        sender: partyBCode,
        date: recDateIso,
      },
    ],
    comments: [
      {
        comment: 'Đề nghị:\n- Đóng tập hồ sơ vào cùng file\n- Bổ sung bìa\n- Bổ sung danh mục hồ sơ\n- Sắp xếp theo đúng danh mục và phân chia rõ ràng.',
        contractorReply: '',
        evaluation: '',
      },
    ],
    conclusion: '',
    conclusionStatus: '',
  };

  if (!cs.refNo) {
    cs.refNo = formatRefNo({
      issueDate: cs.issueDate || todayIso,
      projectCode: cs.projectCode || projectCode,
      partyACode: cs.partyACode || partyACode,
      partyBCode: cs.partyBCode || partyBCode,
      seqNo: cs.seqNo || seqNo,
    });
  }
  // Luôn đồng bộ Tên dự án & Địa điểm theo thông tin chung của CPMS
  if (project?.name) cs.projectTitle = String(project.name).toUpperCase();
  if (project?.location) cs.projectAddress = String(project.location);
  if (!cs.companyName && partyBFull) cs.companyName = partyBFull;
  if (!cs.contractNumber && contractNumber) cs.contractNumber = contractNumber;
  if (typeof cs.repName !== 'string') cs.repName = '';

  const modal = document.createElement('div');
  modal.id = 'cpms-comment-sheet-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9997';

  const labelStyle = 'display:block; font-size:0.76rem; font-weight:700; color:var(--text-secondary); margin-bottom:4px;';
  const cardStyle = 'background:var(--bg-card); border:1px solid var(--border-color); border-radius:10px; padding:12px 14px; display:flex; flex-direction:column; gap:10px;';

  const renderModal = () => {
    modal.innerHTML = `
      <div class="modal-container" style="width:96vw; max-width:1260px; height:92vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:10px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; gap:12px; background:var(--bg-card); flex-wrap:wrap;">
          <div style="min-width:0;">
            <h3 style="margin:0; font-size:1rem; display:flex; align-items:center; gap:8px;">
              <i class="fa-solid fa-file-circle-check" style="color:var(--primary);"></i>
              <span>Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)</span>
            </h3>
            <div style="font-size:0.75rem; color:var(--text-muted); margin-top:2px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:460px;">
              Hồ sơ: <strong>${esc(docDisplayCode)}</strong> — ${esc(docDisplayTitle)}
            </div>
          </div>
          ${(cs.contractNumber || contractScope) ? `
            <div style="flex:1; min-width:220px; max-width:420px; padding:5px 10px; border-radius:8px; background:var(--bg-card-subtle); border:1px solid var(--border-color); display:flex; flex-direction:column; gap:2px; font-size:0.75rem;">
              ${cs.contractNumber ? `
                <div style="display:flex; align-items:center; gap:6px; color:var(--text-main);">
                  <span style="color:var(--text-muted);">Số HĐ:</span>
                  <strong id="cs-contract-no-text" style="color:var(--primary);">${esc(cs.contractNumber)}</strong>
                  <button type="button" id="cs-btn-copy-contract" title="Copy số hợp đồng" style="background:none; border:none; padding:0 2px; cursor:pointer; color:var(--primary); font-size:0.74rem;"><i class="fa-regular fa-copy"></i></button>
                </div>
              ` : ''}
              ${contractScope ? `
                <div style="color:var(--text-secondary); white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(contractScope)}">
                  <span style="color:var(--text-muted);">Hạng mục:</span> <strong>${esc(contractScope)}</strong>
                </div>
              ` : ''}
            </div>
          ` : ''}
          <div style="display:flex; gap:8px; flex-wrap:wrap; flex-shrink:0;">
            <button type="button" id="cs-btn-save" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu phiếu</button>
            <button type="button" id="cs-btn-print" class="button button-outline button-sm" style="color:#dc2626; border-color:#fecaca;"><i class="fa-solid fa-file-pdf"></i> Xuất PDF / In</button>
            <button type="button" id="cs-btn-word" class="button button-outline button-sm" style="color:#0284c7; border-color:#7dd3fc;"><i class="fa-solid fa-file-word"></i> Xuất Word</button>
            <button type="button" id="cs-btn-close" class="button button-outline button-sm">Đóng</button>
          </div>
        </div>

        <div style="display:grid; grid-template-columns: 0.95fr 1.05fr; flex:1; overflow:hidden; background:var(--bg-app);">
          <!-- Cột trái: Nhập liệu -->
          <div style="padding:14px 16px; overflow-y:auto; border-right:1px solid var(--border-color); display:flex; flex-direction:column; gap:12px;">
            <div style="${cardStyle}">
              <div style="display:flex; justify-content:space-between; align-items:center; gap:8px;">
                <span style="font-size:0.78rem; font-weight:800; color:var(--primary); text-transform:uppercase;">1. Thông tin chung &amp; Số tham chiếu</span>
                <span style="font-size:0.71rem; color:var(--text-muted); white-space:nowrap; overflow:hidden; text-overflow:ellipsis; max-width:230px;" title="${esc(cs.projectTitle)} — ${esc(cs.projectAddress)}">${esc(projectCode)} · ${esc(cs.projectAddress || '')}</span>
              </div>
              <div style="display:grid; grid-template-columns: 1fr 1fr; gap:10px;">
                <div><label style="${labelStyle}">Phụ trách</label><input type="text" id="cs-inp-pic" class="form-control" value="${esc(cs.picName)}"></div>
                <div><label style="${labelStyle}">Đơn vị đánh giá</label><input type="text" id="cs-inp-reviewer" class="form-control" value="${esc(cs.reviewerUnit)}"></div>
              </div>
              <div>
                <label style="${labelStyle}">Tên đại diện nhà thầu</label>
                <input type="text" id="cs-inp-repname" class="form-control" value="${esc(cs.repName || '')}" placeholder="Nhập tên đại diện (để trống nếu chỉ ghi tên công ty)">
              </div>
              <div>
                <label style="${labelStyle}">Gửi tới (Đại diện nhà thầu)</label>
                <textarea id="cs-inp-sendto" class="form-control" rows="2" placeholder="VD: Nguyễn Văn A - Công ty CP ...">${esc(cs.sendTo)}</textarea>
              </div>
              <div style="display:grid; grid-template-columns: 1fr 1fr; gap:10px;">
                <div><label style="${labelStyle}">Ngày ban hành</label><input type="date" id="cs-inp-issue" class="form-control" value="${esc(cs.issueDate)}"></div>
                <div><label style="${labelStyle}">Ngày yêu cầu phản hồi</label><input type="date" id="cs-inp-due" class="form-control" value="${esc(cs.replyDueDate)}"></div>
              </div>
              <div>
                <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:4px;">
                  <label style="${labelStyle} margin:0;">Số tham chiếu (theo STT Bên B: <strong>${esc(cs.partyBCode || partyBCode)}</strong>)</label>
                  <button type="button" id="cs-btn-regen-ref" class="button button-outline button-sm" style="padding:1px 7px; font-size:0.71rem;"><i class="fa-solid fa-rotate"></i> Tạo lại</button>
                </div>
                <div style="display:grid; grid-template-columns: 1fr 78px; gap:8px;">
                  <input type="text" id="cs-inp-ref" class="form-control font-mono" style="font-weight:700;" value="${esc(cs.refNo)}">
                  <input type="number" id="cs-inp-seq" class="form-control" min="1" value="${Number(cs.seqNo || seqNo)}" title="Số thứ tự của Bên B">
                </div>
              </div>
              <div style="display:flex; gap:6px; flex-wrap:nowrap; padding-top:6px; border-top:1px dashed var(--border-color); align-items:center; overflow-x:auto;">
                <div style="display:inline-flex; align-items:center; gap:2px; flex-shrink:0;">
                  <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.72rem; padding:4px 8px; white-space:nowrap;">
                    <i class="fa-solid fa-upload"></i> Logo Trái ${assets.leftLogo ? '✓' : ''}
                    <input type="file" id="cs-file-left-logo" accept="image/*" style="display:none;">
                  </label>
                  ${assets.leftLogo ? `<button type="button" class="button button-outline button-sm cs-clear-asset" data-asset-key="leftLogo" title="Xóa Logo Trái" style="padding:4px 6px; color:var(--danger);">&times;</button>` : ''}
                </div>
                <div style="display:inline-flex; align-items:center; gap:2px; flex-shrink:0;">
                  <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.72rem; padding:4px 8px; white-space:nowrap;">
                    <i class="fa-solid fa-upload"></i> Logo Phải ${assets.rightLogo ? '✓' : ''}
                    <input type="file" id="cs-file-right-logo" accept="image/*" style="display:none;">
                  </label>
                  ${assets.rightLogo ? `<button type="button" class="button button-outline button-sm cs-clear-asset" data-asset-key="rightLogo" title="Xóa Logo Phải" style="padding:4px 6px; color:var(--danger);">&times;</button>` : ''}
                </div>
                <div style="display:inline-flex; align-items:center; gap:2px; flex-shrink:0;">
                  <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.72rem; padding:4px 8px; white-space:nowrap;">
                    <i class="fa-solid fa-signature"></i> Chữ ký ${assets.picSignature ? '✓' : ''}
                    <input type="file" id="cs-file-sig" accept="image/*" style="display:none;">
                  </label>
                  ${assets.picSignature ? `<button type="button" class="button button-outline button-sm cs-clear-asset" data-asset-key="picSignature" title="Xóa Chữ ký" style="padding:4px 6px; color:var(--danger);">&times;</button>` : ''}
                </div>
              </div>
              <div style="display:flex; align-items:center; justify-content:space-between; gap:8px; padding-top:6px; border-top:1px dashed var(--border-color); flex-wrap:wrap;">
                <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.74rem; padding:4px 10px; color:#059669; border-color:#a7f3d0;">
                  <i class="fa-solid fa-paperclip"></i> Đính kèm bản scan (Lưu Drive)
                  <input type="file" id="cs-file-scan" accept=".pdf,image/*,.doc,.docx" style="display:none;">
                </label>
                ${cs.scanFile?.name ? `
                  <div style="display:inline-flex; align-items:center; gap:6px; font-size:0.75rem; min-width:0;">
                    <i class="fa-brands fa-google-drive" style="color:#059669;"></i>
                    ${cs.scanFile.url
                      ? `<a href="${esc(cs.scanFile.url)}" target="_blank" style="color:#059669; font-weight:700; text-decoration:underline; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(cs.scanFile.drivePath || cs.scanFile.name)}">${esc(cs.scanFile.name)}</a>`
                      : `<span style="color:#059669; font-weight:700; max-width:190px; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;">${esc(cs.scanFile.name)}</span>`}
                    <button type="button" id="cs-clear-scan" title="Xóa bản scan đính kèm" style="background:none; border:none; padding:0 4px; cursor:pointer; color:var(--danger); font-weight:700;">&times;</button>
                  </div>
                ` : `<span style="font-size:0.72rem; color:var(--text-muted);">Chưa đính kèm bản scan</span>`}
              </div>
            </div>

            <div style="${cardStyle}">
              <div style="display:flex; justify-content:space-between; align-items:center;">
                <span style="font-size:0.78rem; font-weight:800; color:var(--primary); text-transform:uppercase;">2. Danh sách đệ trình (${cs.submissions.length})</span>
                <button type="button" id="cs-add-sub" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
              </div>
              <div style="display:flex; flex-direction:column; gap:8px;">
                ${cs.submissions.map((s, idx) => `
                  <div style="padding:8px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card-subtle); display:flex; flex-direction:column; gap:6px;">
                    <textarea class="form-control cs-sub-inp" data-idx="${idx}" data-f="title" rows="2" style="width:100%; resize:vertical; line-height:1.38;" placeholder="Tiêu đề / mã hồ sơ / mô tả ngắn gọn...">${esc(s.title)}</textarea>
                    <div style="display:grid; grid-template-columns: 1fr 136px auto; gap:6px; align-items:center;">
                      <input type="text" class="form-control cs-sub-inp" data-idx="${idx}" data-f="sender" value="${esc(s.sender)}" placeholder="Bên gửi">
                      <input type="date" class="form-control cs-sub-inp" data-idx="${idx}" data-f="date" value="${esc(s.date)}">
                      <button type="button" class="button button-outline button-sm cs-del-sub" data-idx="${idx}" style="color:var(--danger); padding:4px 8px;" title="Xóa dòng">&times;</button>
                    </div>
                  </div>
                `).join('')}
              </div>
            </div>

            <div style="${cardStyle}">
              <div style="display:flex; justify-content:space-between; align-items:center;">
                <span style="font-size:0.78rem; font-weight:800; color:var(--primary); text-transform:uppercase;">3. Ý kiến nhận xét &amp; Kết luận (${cs.comments.length})</span>
                <button type="button" id="cs-add-cmt" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm nhận xét</button>
              </div>
              <div style="display:flex; flex-direction:column; gap:8px;">
                ${cs.comments.map((c, idx) => `
                  <div style="padding:10px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card-subtle); display:flex; flex-direction:column; gap:6px;">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                      <strong style="font-size:0.76rem;">Mục #${idx + 1}</strong>
                      <button type="button" class="button button-outline button-sm cs-del-cmt" data-idx="${idx}" style="color:var(--danger); padding:2px 6px; font-size:0.72rem;">Xóa</button>
                    </div>
                    <textarea class="form-control cs-cmt-inp" data-idx="${idx}" data-f="comment" rows="3" placeholder="Nội dung ý kiến nhận xét...">${esc(c.comment)}</textarea>
                    <div style="display:grid; grid-template-columns: 1.3fr 1fr; gap:8px;">
                      <input type="text" class="form-control cs-cmt-inp" data-idx="${idx}" data-f="contractorReply" value="${esc(c.contractorReply)}" placeholder="Phản hồi của Nhà thầu">
                      <input type="text" class="form-control cs-cmt-inp" data-idx="${idx}" data-f="evaluation" value="${esc(c.evaluation)}" placeholder="Đánh giá (Đạt / Chưa đạt...)">
                    </div>
                  </div>
                `).join('')}
              </div>
              <div style="display:grid; grid-template-columns: 1.8fr 1fr; gap:10px; margin-top:4px;">
                <div><label style="${labelStyle}">Kết luận &amp; Khuyến nghị</label><input type="text" id="cs-inp-conclusion" class="form-control" value="${esc(cs.conclusion || '')}"></div>
                <div><label style="${labelStyle}">Đánh giá chung</label><input type="text" id="cs-inp-concl-st" class="form-control" value="${esc(cs.conclusionStatus || '')}" placeholder="VD: Yêu cầu sửa"></div>
              </div>
            </div>
          </div>

          <!-- Cột phải: Xem trước trang A4 -->
          <div style="padding:16px; overflow:auto; background:#cbd5e1; display:flex; justify-content:center; align-items:flex-start;">
            <div id="cs-preview-sheet" style="width:210mm; min-height:297mm; background:#fff; padding:14mm 15mm; box-shadow:0 10px 28px rgba(15,23,42,0.22); zoom:0.86;">
              ${buildCommentSheetPrintableHtml(cs, assets)}
            </div>
          </div>
        </div>
      </div>
    `;

    const refreshPreview = () => {
      const box = modal.querySelector('#cs-preview-sheet');
      if (box) box.innerHTML = buildCommentSheetPrintableHtml(cs, assets);
    };

    const syncInputs = () => {
      cs.picName = modal.querySelector('#cs-inp-pic').value;
      cs.repName = modal.querySelector('#cs-inp-repname')?.value || '';
      cs.sendTo = modal.querySelector('#cs-inp-sendto').value;
      cs.issueDate = modal.querySelector('#cs-inp-issue').value;
      cs.replyDueDate = modal.querySelector('#cs-inp-due').value;
      cs.refNo = modal.querySelector('#cs-inp-ref').value;
      cs.seqNo = Number(modal.querySelector('#cs-inp-seq').value || 1);
      cs.reviewerUnit = modal.querySelector('#cs-inp-reviewer').value;
      cs.conclusion = modal.querySelector('#cs-inp-conclusion').value;
      cs.conclusionStatus = modal.querySelector('#cs-inp-concl-st').value;
      assets.defaultPicName = cs.picName;
      saveAssets(assets);
      refreshPreview();
    };

    const regenRefNo = () => {
      cs.seqNo = Number(modal.querySelector('#cs-inp-seq').value || 1);
      cs.issueDate = modal.querySelector('#cs-inp-issue').value;
      cs.refNo = formatRefNo({
        issueDate: cs.issueDate,
        projectCode: cs.projectCode || projectCode,
        partyACode: cs.partyACode || partyACode,
        partyBCode: cs.partyBCode || partyBCode,
        seqNo: cs.seqNo,
      });
      modal.querySelector('#cs-inp-ref').value = cs.refNo;
      refreshPreview();
    };

    modal.querySelector('#cs-btn-regen-ref')?.addEventListener('click', regenRefNo);
    modal.querySelector('#cs-inp-seq')?.addEventListener('change', regenRefNo);
    modal.querySelector('#cs-inp-issue')?.addEventListener('change', regenRefNo);

    modal.querySelector('#cs-btn-copy-contract')?.addEventListener('click', async () => {
      const text = cs.contractNumber || '';
      if (!text) return;
      try {
        await navigator.clipboard.writeText(text);
        showNotify(`Đã copy số hợp đồng: ${text}`, 'success');
      } catch (_) {
        showNotify(`Số hợp đồng: ${text}`, 'info');
      }
    });

    modal.querySelector('#cs-inp-repname')?.addEventListener('input', () => {
      const rep = (modal.querySelector('#cs-inp-repname')?.value || '').trim();
      const baseCompany = (cs.companyName || partyBFull || '').trim();
      const nextSendTo = rep
        ? (baseCompany ? `${rep} - ${baseCompany}` : rep)
        : baseCompany;
      const sendToEl = modal.querySelector('#cs-inp-sendto');
      if (sendToEl) sendToEl.value = nextSendTo;
      cs.repName = modal.querySelector('#cs-inp-repname')?.value || '';
      cs.sendTo = nextSendTo;
      refreshPreview();
    });

    ['#cs-inp-pic', '#cs-inp-sendto', '#cs-inp-due', '#cs-inp-ref', '#cs-inp-reviewer', '#cs-inp-conclusion', '#cs-inp-concl-st'].forEach((s) => {
      modal.querySelector(s)?.addEventListener('input', syncInputs);
      modal.querySelector(s)?.addEventListener('change', syncInputs);
    });

    modal.querySelectorAll('.cs-sub-inp').forEach((inp) => {
      inp.addEventListener('input', () => {
        const it = cs.submissions[Number(inp.getAttribute('data-idx'))];
        if (it) { it[inp.getAttribute('data-f')] = inp.value; refreshPreview(); }
      });
    });
    modal.querySelectorAll('.cs-cmt-inp').forEach((inp) => {
      inp.addEventListener('input', () => {
        const it = cs.comments[Number(inp.getAttribute('data-idx'))];
        if (it) { it[inp.getAttribute('data-f')] = inp.value; refreshPreview(); }
      });
    });

    modal.querySelector('#cs-add-sub')?.addEventListener('click', () => {
      cs.submissions.push({ title: '', sender: partyBCode, date: recDateIso });
      renderModal();
    });
    modal.querySelectorAll('.cs-del-sub').forEach((btn) => {
      btn.addEventListener('click', () => {
        cs.submissions.splice(Number(btn.getAttribute('data-idx')), 1);
        renderModal();
      });
    });
    modal.querySelector('#cs-add-cmt')?.addEventListener('click', () => {
      cs.comments.push({ comment: '', contractorReply: '', evaluation: '' });
      renderModal();
    });
    modal.querySelectorAll('.cs-del-cmt').forEach((btn) => {
      btn.addEventListener('click', () => {
        cs.comments.splice(Number(btn.getAttribute('data-idx')), 1);
        renderModal();
      });
    });

    const bindImgUpload = (sel, key) => {
      modal.querySelector(sel)?.addEventListener('change', async (e) => {
        const file = e.target.files?.[0];
        if (!file) return;
        assets[key] = await compressImageFile(file);
        saveAssets(assets);
        renderModal();
      });
    };
    bindImgUpload('#cs-file-left-logo', 'leftLogo');
    bindImgUpload('#cs-file-right-logo', 'rightLogo');
    bindImgUpload('#cs-file-sig', 'picSignature');
    modal.querySelectorAll('.cs-clear-asset').forEach((btn) => {
      btn.addEventListener('click', () => {
        const k = btn.getAttribute('data-asset-key');
        if (k) { delete assets[k]; saveAssets(assets); renderModal(); }
      });
    });

    modal.querySelector('#cs-file-scan')?.addEventListener('change', async (e) => {
      const file = e.target.files?.[0];
      if (!file) return;
      if (typeof onUploadScan !== 'function') {
        showNotify('Chức năng tải bản scan lên Drive chưa sẵn sàng.', 'warning');
        return;
      }
      try {
        showNotify(`Đang tải bản scan "${file.name}" lên Google Drive...`, 'info');
        const res = await onUploadScan(file, cs);
        if (!res?.uploaded) {
          showNotify('Vui lòng đăng nhập Google Drive trước khi đính kèm bản scan.', 'warning');
          return;
        }
        cs.scanFile = {
          name: file.name,
          driveName: res.driveName || file.name,
          fileId: res.fileId || '',
          url: res.webViewLink || '',
          drivePath: res.drivePath || '',
          uploadedAt: new Date().toISOString(),
        };
        if (typeof onSaveDoc === 'function') await onSaveDoc(cs, assets);
        renderModal();
      } catch (err) {
        showNotify(`Lỗi upload bản scan: ${err?.message || err}`, 'error');
      }
    });

    modal.querySelector('#cs-clear-scan')?.addEventListener('click', async () => {
      delete cs.scanFile;
      if (typeof onSaveDoc === 'function') await onSaveDoc(cs, assets);
      renderModal();
    });

    modal.querySelector('#cs-btn-close')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#cs-btn-save')?.addEventListener('click', async () => {
      const saveBtn = modal.querySelector('#cs-btn-save');
      const oldHtml = saveBtn ? saveBtn.innerHTML : '';
      if (saveBtn) {
        saveBtn.disabled = true;
        saveBtn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang lưu & đồng bộ...';
      }
      try {
        syncInputs();
        if (typeof onSaveDoc === 'function') await onSaveDoc(cs, assets);
        if (saveBtn) {
          saveBtn.innerHTML = '<i class="fa-solid fa-check"></i> Đã lưu!';
          setTimeout(() => {
            if (document.body.contains(saveBtn)) {
              saveBtn.disabled = false;
              saveBtn.innerHTML = oldHtml;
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
    modal.querySelector('#cs-btn-print')?.addEventListener('click', () => {
      syncInputs();
      const body = buildCommentSheetPrintableHtml(cs, assets);
      const w = window.open('', '_blank', 'width=900,height=760');
      if (!w) return;
      w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title></title><style>
        @page { size: A4; margin: 0; }
        body { margin: 0; padding: 13mm 14mm 18mm 14mm; box-sizing: border-box; }
        .cs-sheet-footer { position: fixed; bottom: 10mm; left: 14mm; right: 14mm; margin-top: 0 !important; }
      </style></head><body>${body}</body></html>`);
      w.document.close();
      w.focus();
      setTimeout(() => w.print(), 250);
    });
    modal.querySelector('#cs-btn-word')?.addEventListener('click', () => {
      syncInputs();
      const body = buildCommentSheetPrintableHtml(cs, assets);
      const html = `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"><meta charset='utf-8'><style>body,table,td,th,div,span{font-family:Arial,"Times New Roman",sans-serif;}</style></head><body>${body}</body></html>`;
      const blob = new Blob(['\ufeff', html], { type: 'application/msword;charset=utf-8' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `${(cs.refNo || 'Ban_nhan_xet').replace(/[^a-zA-Z0-9_.-]/g, '_')}.doc`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 1500);
    });
  };

  document.body.appendChild(modal);
  renderModal();
}

/**
 * Modal Quản lý Danh sách Phiếu kiểm tra hồ sơ (tất cả nhà thầu, tìm kiếm, lọc, tạo mới & lưu Drive)
 */
export function openCommentSheetManagerModal({
  selectedDoc,
  selectedContract,
  project,
  allDocs = [],
  contracts = [],
  getReceivedDate,
  onSaveDoc,
  onDeleteCommentSheet,
  onEnsureHsclFolders,
  onUploadToDrive,
}) {
  document.getElementById('cpms-cs-manager-modal')?.remove();
  const ctrMap = new Map((contracts || []).map((c) => [c.id, c]));
  const filter = { q: '', contractor: '' };

  const modal = document.createElement('div');
  modal.id = 'cpms-cs-manager-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9995';

  const getAllSheetEntries = () => {
    return (allDocs || [])
      .filter((d) => d && d.commentSheet && typeof d.commentSheet === 'object')
      .map((d) => {
        const c = ctrMap.get(d.contract_id) || null;
        const cs = d.commentSheet;
        const partyB = cs.partyBCode || extractShortCode(c, 'b');
        const partyBName = c?.company_b || cs.sendTo || partyB;
        return { doc: d, contract: c, cs, partyB, partyBName };
      })
      .sort((a, b) => String(b.cs.issueDate || '').localeCompare(String(a.cs.issueDate || '')));
  };

  const buildWordHtmlForCs = (cs, assets) => {
    const body = buildCommentSheetPrintableHtml(cs, assets);
    return `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta http-equiv="Content-Type" content="text/html; charset=UTF-8"><meta charset='utf-8'><style>body,table,td,th,div,span{font-family:Arial,"Times New Roman",sans-serif;}</style></head><body>${body}</body></html>`;
  };

  const renderManager = () => {
    const entries = getAllSheetEntries();
    const partyOptions = Array.from(new Set(entries.map((e) => e.partyB).filter(Boolean))).sort();
    const filtered = entries.filter((e) => {
      if (filter.contractor && e.partyB !== filter.contractor) return false;
      if (filter.q) {
        const hay = `${e.cs.refNo || ''} ${e.partyB} ${e.partyBName} ${e.doc.title || ''} ${e.cs.submissions?.[0]?.title || ''}`.toLowerCase();
        if (!hay.includes(filter.q.toLowerCase())) return false;
      }
      return true;
    });

    const usableContracts = (contracts || []).filter((c) => !c.is_cpb && c.contract_type !== 'CPB');

    modal.innerHTML = `
      <div class="modal-container" style="width:95vw; max-width:1160px; max-height:90vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:14px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; background:var(--bg-card);">
          <div>
            <h3 style="margin:0; font-size:1.05rem;"><i class="fa-solid fa-folder-tree" style="color:var(--primary);"></i> Quản lý Phiếu kiểm tra hồ sơ (Comment Sheets)</h3>
            <div style="font-size:0.78rem; color:var(--text-muted); margin-top:2px;">Tổng hợp tất cả các phiếu theo từng nhà thầu &amp; lưu trữ trong thư mục <code>HSCL</code> trên Google Drive</div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" id="csm-btn-ensure-folders" class="button button-outline button-sm" title="Tạo cây thư mục HSCL chuẩn (Vật liệu, Nghiệm thu, SPT/ITP/CMT/RFA/Drawings...) trên Drive cho HĐ đang chọn">
              <i class="fa-brands fa-google-drive" style="color:#2563eb;"></i> Tạo thư mục HSCL
            </button>
            <button type="button" id="csm-btn-new" class="button button-primary button-sm">
              <i class="fa-solid fa-plus"></i> Tạo Phiếu Ktra HS mới
            </button>
            <button type="button" id="csm-btn-close" class="button button-outline button-sm">Đóng</button>
          </div>
        </div>

        <div style="padding:10px 18px; border-bottom:1px solid var(--border-color); display:flex; flex-wrap:wrap; gap:10px; align-items:center; background:var(--bg-card-subtle);">
          <input type="text" id="csm-filter-q" class="form-control" value="${esc(filter.q)}" placeholder="Tìm theo Số tham chiếu, nội dung hồ sơ, nhà thầu..." style="flex:1; min-width:240px;">
          <select id="csm-filter-ctr" class="form-control" style="width:200px;">
            <option value="">Tất cả nhà thầu (${entries.length})</option>
            ${partyOptions.map((p) => `<option value="${esc(p)}" ${filter.contractor === p ? 'selected' : ''}>Nhà thầu: ${esc(p)}</option>`).join('')}
          </select>
          <select id="csm-new-contract" class="form-control" style="width:260px;" title="Chọn Hợp đồng để tạo phiếu mới hoặc tạo thư mục HSCL">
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
                <th style="width:160px;">Nhà thầu (Bên B)</th>
                <th>Hồ sơ đệ trình</th>
                <th style="width:96px; text-align:center;">Ban hành</th>
                <th style="width:96px; text-align:center;">Hạn PH</th>
                <th style="width:110px; text-align:center;">Drive HSCL</th>
                <th style="width:165px; text-align:right;">Thao tác</th>
              </tr>
            </thead>
            <tbody>
              ${filtered.length === 0 ? `
                <tr><td colspan="8" style="text-align:center; padding:36px; color:var(--text-muted);">
                  Chưa có Phiếu kiểm tra hồ sơ nào. Bấm <strong>+ Tạo Phiếu Ktra HS mới</strong> để lập phiếu đầu tiên.
                </td></tr>
              ` : filtered.map((e, i) => `
                <tr>
                  <td style="text-align:center; font-weight:700;">${i + 1}</td>
                  <td class="font-mono" style="font-weight:700; color:var(--primary);">${esc(e.cs.refNo || '—')}</td>
                  <td>
                    <strong>${esc(e.partyB)}</strong>
                    <div style="font-size:0.72rem; color:var(--text-muted);">${esc(e.contract?.contract_no || '')}</div>
                  </td>
                  <td>
                    <div style="font-weight:600;">${esc(e.cs.submissions?.[0]?.title || e.doc.title || e.doc.name || '—')}</div>
                    ${e.cs.conclusionStatus ? `<div style="font-size:0.72rem; color:#059669;">KQ: ${esc(e.cs.conclusionStatus)}</div>` : ''}
                  </td>
                  <td style="text-align:center;">${esc(fmtDateVN(e.cs.issueDate))}</td>
                  <td style="text-align:center;">${esc(fmtDateVN(e.cs.replyDueDate))}</td>
                  <td style="text-align:center;">
                    ${e.cs.driveFileId
                      ? `<span style="color:#059669; font-weight:700; font-size:0.74rem;"><i class="fa-solid fa-check"></i> Đã lưu</span>`
                      : `<span style="color:var(--text-muted); font-size:0.74rem;">Chưa sync</span>`}
                    ${e.cs.scanFile?.name
                      ? `<div style="margin-top:2px;"><a href="${esc(e.cs.scanFile.url || '#')}" target="_blank" style="color:#0284c7; font-size:0.71rem; font-weight:700; text-decoration:underline;" title="${esc(e.cs.scanFile.name)}"><i class="fa-solid fa-paperclip"></i> Bản scan</a></div>`
                      : ''}
                  </td>
                  <td style="text-align:right; white-space:nowrap;">
                    <label class="button button-outline button-sm" style="margin:0; cursor:pointer; color:#059669; border-color:#a7f3d0;" title="Đính kèm bản scan lên Drive">
                      <i class="fa-solid fa-paperclip"></i>
                      <input type="file" class="csm-scan-input" data-doc-id="${esc(e.doc.id)}" accept=".pdf,image/*,.doc,.docx" style="display:none;">
                    </label>
                    <button type="button" class="button button-outline button-sm csm-edit" data-doc-id="${esc(e.doc.id)}" title="Mở / Sửa phiếu"><i class="fa-solid fa-pen-to-square"></i></button>
                    <button type="button" class="button button-outline button-sm csm-print" data-doc-id="${esc(e.doc.id)}" style="color:#dc2626;" title="Xuất PDF / In"><i class="fa-solid fa-file-pdf"></i></button>
                    <button type="button" class="button button-outline button-sm csm-word" data-doc-id="${esc(e.doc.id)}" style="color:#0284c7;" title="Tải Word"><i class="fa-solid fa-file-word"></i></button>
                    <button type="button" class="button button-outline button-sm csm-del" data-doc-id="${esc(e.doc.id)}" style="color:var(--danger);" title="Xóa phiếu"><i class="fa-solid fa-trash"></i></button>
                  </td>
                </tr>
              `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    `;

    modal.querySelector('#csm-btn-close')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#csm-filter-q')?.addEventListener('input', (ev) => {
      filter.q = ev.target.value;
      renderManager();
      const el = document.getElementById('csm-filter-q');
      if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
    });
    modal.querySelector('#csm-filter-ctr')?.addEventListener('change', (ev) => {
      filter.contractor = ev.target.value;
      renderManager();
    });

    const getChosenContract = () => {
      const cid = modal.querySelector('#csm-new-contract')?.value;
      return ctrMap.get(cid) || selectedContract || usableContracts[0] || null;
    };

    modal.querySelector('#csm-btn-ensure-folders')?.addEventListener('click', async () => {
      const c = getChosenContract();
      if (!c || typeof onEnsureHsclFolders !== 'function') return;
      try {
        window.showToast?.('Đang tạo cây thư mục HSCL trên Google Drive...', 'info');
        const path = await onEnsureHsclFolders(c);
        window.showToast?.(`Đã tạo xong cây thư mục HSCL tại: ${path}`, 'success');
      } catch (err) {
        window.showToast?.(err.message || 'Lỗi tạo thư mục Drive', 'error');
      }
    });

    const uploadScanFileForCs = async (file, csData, contractObj) => {
      if (typeof onUploadToDrive !== 'function' || !contractObj) return { uploaded: false };
      const extMatch = String(file.name || '').match(/(\.[a-z0-9]+)$/i);
      const ext = extMatch ? extMatch[1] : '.pdf';
      const driveName = `${(csData.refNo || 'Ban_nhan_xet').replace(/[^a-zA-Z0-9_.-]/g, '_')}_Scan${ext}`;
      const res = await onUploadToDrive({
        contract: contractObj,
        fileName: driveName,
        blob: file,
        mimeType: file.type || 'application/octet-stream',
      });
      return { ...res, driveName };
    };

    const openEditorFor = (docObj, contractObj, isNewDoc) => {
      const recDate = typeof getReceivedDate === 'function' ? getReceivedDate(docObj, contractObj) : '';
      openCommentSheetModal({
        doc: docObj,
        contract: contractObj,
        project,
        receivedDate: recDate,
        allDocs,
        contracts,
        onUploadScan: (file, csData) => uploadScanFileForCs(file, csData, contractObj),
        onSaveDoc: async (csData, assets) => {
          docObj.commentSheet = csData;
          if (isNewDoc) {
            docObj.doc_no = csData.refNo || docObj.doc_no;
            docObj.title = csData.submissions?.[0]?.title || `Phiếu kiểm tra HS - ${csData.refNo}`;
            docObj.category = 'CMT';
            docObj.hscl_folder = 'Correspondence/CMT';
          }
          if (typeof onUploadToDrive === 'function' && contractObj) {
            try {
              const fileName = `${(csData.refNo || 'Ban_nhan_xet').replace(/[^a-zA-Z0-9_.-]/g, '_')}.doc`;
              const res = await onUploadToDrive({
                contract: contractObj,
                fileName,
                wordHtml: buildWordHtmlForCs(csData, assets),
              });
              if (res?.uploaded) {
                csData.driveFileId = res.fileId || 'synced';
                csData.drivePath = res.drivePath || '';
              }
            } catch (err) {
              console.warn('Lỗi upload Comment Sheet lên Drive:', err);
            }
          }
          if (typeof onSaveDoc === 'function') await onSaveDoc(docObj, isNewDoc);
          showNotify(
            csData.driveFileId
              ? 'Đã lưu Phiếu kiểm tra HS & đồng bộ lên Google Drive (HSCL)!'
              : 'Đã lưu Phiếu kiểm tra HS (chưa đăng nhập Drive để tải file lên).',
            'success'
          );
          renderManager();
        },
      });
    };

    modal.querySelector('#csm-btn-new')?.addEventListener('click', () => {
      const c = getChosenContract();
      const useSelectedDoc = Boolean(selectedDoc && !selectedDoc.commentSheet && selectedDoc.contract_id === c?.id);
      const targetDoc = useSelectedDoc ? selectedDoc : {
        id: `DOC-CMT-${Date.now()}`,
        project_id: project?.id || c?.project_id || '',
        contract_id: c?.id || 'UNASSIGNED',
        category: 'CMT',
        hscl_folder: 'Correspondence/CMT',
        doc_no: '',
        title: selectedDoc && selectedDoc.contract_id === c?.id ? (selectedDoc.title || selectedDoc.name || '') : '',
        status: 'Checking',
        submission_date: new Date().toISOString().slice(0, 10),
        version: '1',
      };
      openEditorFor(targetDoc, c, !useSelectedDoc);
    });

    modal.querySelectorAll('.csm-scan-input').forEach((inp) => {
      inp.addEventListener('change', async (ev) => {
        const file = ev.target.files?.[0];
        if (!file) return;
        const docObj = allDocs.find((d) => d.id === inp.getAttribute('data-doc-id'));
        if (!docObj?.commentSheet) return;
        const cObj = ctrMap.get(docObj.contract_id) || selectedContract || usableContracts[0] || null;
        try {
          showNotify(`Đang tải bản scan "${file.name}" lên Google Drive...`, 'info');
          const res = await uploadScanFileForCs(file, docObj.commentSheet, cObj);
          if (!res?.uploaded) {
            showNotify('Vui lòng đăng nhập Google Drive trước khi đính kèm bản scan.', 'warning');
            return;
          }
          docObj.commentSheet.scanFile = {
            name: file.name,
            driveName: res.driveName || file.name,
            fileId: res.fileId || '',
            url: res.webViewLink || '',
            drivePath: res.drivePath || '',
            uploadedAt: new Date().toISOString(),
          };
          if (typeof onSaveDoc === 'function') await onSaveDoc(docObj, false);
          showNotify(`Đã đính kèm bản scan "${file.name}" lên Drive!`, 'success');
          renderManager();
        } catch (err) {
          showNotify(`Lỗi upload bản scan: ${err?.message || err}`, 'error');
        }
      });
    });

    modal.querySelectorAll('.csm-edit').forEach((btn) => {
      btn.addEventListener('click', () => {
        const docObj = allDocs.find((d) => d.id === btn.getAttribute('data-doc-id'));
        if (!docObj) return;
        openEditorFor(docObj, ctrMap.get(docObj.contract_id) || null, false);
      });
    });

    modal.querySelectorAll('.csm-print').forEach((btn) => {
      btn.addEventListener('click', () => {
        const docObj = allDocs.find((d) => d.id === btn.getAttribute('data-doc-id'));
        if (!docObj?.commentSheet) return;
        const body = buildCommentSheetPrintableHtml(docObj.commentSheet, loadSavedAssets());
        const w = window.open('', '_blank', 'width=900,height=760');
        if (!w) return;
        w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title></title><style>
          @page { size: A4; margin: 0; }
          body { margin: 0; padding: 13mm 14mm 18mm 14mm; box-sizing: border-box; }
          .cs-sheet-footer { position: fixed; bottom: 10mm; left: 14mm; right: 14mm; margin-top: 0 !important; }
        </style></head><body>${body}</body></html>`);
        w.document.close();
        w.focus();
        setTimeout(() => w.print(), 250);
      });
    });

    modal.querySelectorAll('.csm-word').forEach((btn) => {
      btn.addEventListener('click', () => {
        const docObj = allDocs.find((d) => d.id === btn.getAttribute('data-doc-id'));
        if (!docObj?.commentSheet) return;
        const csData = docObj.commentSheet;
        const blob = new Blob(['\ufeff', buildWordHtmlForCs(csData, loadSavedAssets())], { type: 'application/msword' });
        const a = document.createElement('a');
        a.href = URL.createObjectURL(blob);
        a.download = `${(csData.refNo || 'Ban_nhan_xet').replace(/[^a-zA-Z0-9_.-]/g, '_')}.doc`;
        a.click();
        setTimeout(() => URL.revokeObjectURL(a.href), 1500);
      });
    });

    modal.querySelectorAll('.csm-del').forEach((btn) => {
      btn.addEventListener('click', async () => {
        const docObj = allDocs.find((d) => d.id === btn.getAttribute('data-doc-id'));
        if (!docObj || !confirm(`Xóa Phiếu kiểm tra hồ sơ "${docObj.commentSheet?.refNo || docObj.id}"?`)) return;
        if (typeof onDeleteCommentSheet === 'function') await onDeleteCommentSheet(docObj);
        renderManager();
      });
    });
  };

  document.body.appendChild(modal);
  renderManager();
}
