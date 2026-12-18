/**
 * MAIO CPMS — Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)
 * Mở trực tiếp từ Reminder, tự động nạp dữ liệu từ hồ sơ đang chọn,
 * cho phép nhập liệu, lưu trữ vào hồ sơ và xuất PDF / Word chuẩn mẫu.
 */

const STORAGE_ASSETS_KEY = 'maio_comment_sheet_assets_v1';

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

function compressImageFile(file, maxW = 280, maxH = 120) {
  return new Promise((resolve, reject) => {
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        const ratio = Math.min(maxW / (img.width || maxW), maxH / (img.height || maxH), 1);
        const w = Math.max(1, Math.round((img.width || maxW) * ratio));
        const h = Math.max(1, Math.round((img.height || maxH) * ratio));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.clearRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/png'));
      };
      img.onerror = () => reject(new Error('Không đọc được tệp ảnh'));
      img.src = reader.result;
    };
    reader.onerror = () => reject(new Error('Lỗi đọc tệp'));
    reader.readAsDataURL(file);
  });
}

export function buildCommentSheetPrintableHtml(cs, assets) {
  const subs = Array.isArray(cs.submissions) ? cs.submissions : [];
  const comments = Array.isArray(cs.comments) ? cs.comments : [];

  const leftLogoHtml = assets.leftLogo
    ? `<img src="${assets.leftLogo}" style="max-height:46px; max-width:130px; object-fit:contain;">`
    : `<div style="font-weight:800; font-size:15px; color:#0284c7; letter-spacing:0.5px;">VINAENCO</div>`;

  const rightLogoHtml = assets.rightLogo
    ? `<img src="${assets.rightLogo}" style="max-height:46px; max-width:130px; object-fit:contain;">`
    : `<div style="display:inline-flex; font-weight:800; font-size:14px; border:1px solid #94a3b8;"><span style="background:#7f8c8d; color:#fff; padding:6px 8px;">VNCN</span><span style="background:#e67e22; color:#fff; padding:6px 8px;">E&amp;C</span></div>`;

  const sigHtml = assets.picSignature
    ? `<img src="${assets.picSignature}" style="max-height:48px; max-width:140px; object-fit:contain;">`
    : '';

  return `
    <div style="font-family: Arial, Helvetica, sans-serif; color:#111827; font-size:11.5px; line-height:1.4; position:relative;">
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
          <td style="border:1px solid #334155; text-align:center; vertical-align:middle; padding:6px; font-weight:800; font-size:14px; letter-spacing:0.4px;">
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
          <td style="border:1px solid #334155; padding:6px 8px;">${esc(cs.refNo || '')}</td>
          <td style="border:1px solid #334155; padding:6px 8px;"></td>
          <td style="border:1px solid #334155; padding:6px 8px;"></td>
        </tr>
      </table>

      <div style="font-weight:800; font-size:11.5px; text-transform:uppercase; margin:10px 0 6px;">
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

      <div style="font-weight:800; font-size:11.5px; text-transform:uppercase; margin:10px 0 6px;">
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
            <td colspan="2" style="border:1px solid #334155; padding:7px 8px; font-weight:800;">
              KẾT LUẬN VÀ CÁC KHUYẾN NGHỊ${cs.conclusion ? `: <span style="font-weight:500;">${esc(cs.conclusion)}</span>` : ''}
            </td>
            <td style="border:1px solid #334155; padding:7px 8px;"></td>
            <td style="border:1px solid #334155; padding:7px 8px; text-align:center; font-weight:700;">${esc(cs.conclusionStatus || '')}</td>
          </tr>
        </tbody>
      </table>

      <div style="font-size:10.5px; line-height:1.45; margin-top:8px;">
        Lưu ý: Bất cứ phần xem xét hay nhận xét nào từ phía đại diện của ${esc(cs.reviewerUnit || 'VNCN E&C')} cũng không giúp làm giảm thiểu hay giảm bớt trách nhiệm của Nhà thầu cũng như là không làm giảm bớt nghĩa vụ phải đảm bảo là những đệ trình này tuân thủ theo đúng hợp đồng với các yêu cầu của luật pháp và chính quyền địa phương.
      </div>

      <div style="display:flex; justify-content:space-between; font-size:10.5px; margin-top:26px; padding-top:8px; color:#334155;">
        <span>${esc(cs.footerLeft || 'CHC1 – Comment Sheet')}</span>
        <span>1/1</span>
      </div>
    </div>
  `;
}

export function openCommentSheetModal({ doc, contract, project, onSaveDoc }) {
  document.getElementById('cpms-comment-sheet-modal')?.remove();
  const assets = loadSavedAssets();
  const todayIso = new Date().toISOString().slice(0, 10);
  const recDateIso = toIsoDate(doc?.received_date || doc?.processed_date || '') || todayIso;

  const saved = doc?.commentSheet && typeof doc.commentSheet === 'object' ? doc.commentSheet : null;
  const cs = saved ? JSON.parse(JSON.stringify(saved)) : {
    projectTitle: String(project?.name || 'WESTLAKE RESIDENTIAL PROJECT').toUpperCase(),
    projectAddress: project?.location || 'Phu Thuong, Xuan La, Tay Ho, Hanoi',
    picName: assets.defaultPicName || 'Mai Văn Hiếu',
    sendTo: contract?.party_b ? `Nhà thầu ${contract.party_b}` : '',
    issueDate: todayIso,
    replyDueDate: addDaysIso(todayIso, 7),
    refNo: doc?.document_number || doc?.name || '',
    reviewerUnit: 'VNCN E&C',
    footerLeft: `${project?.code || 'CHC1'} – Comment Sheet`,
    submissions: [
      {
        title: doc?.name || doc?.document_number || 'Hồ sơ đệ trình',
        sender: contract?.party_b || '',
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

  const modal = document.createElement('div');
  modal.id = 'cpms-comment-sheet-modal';
  modal.className = 'modal-overlay';
  modal.style.zIndex = '9996';

  const renderModal = () => {
    modal.innerHTML = `
      <div class="modal-container" style="width:96vw; max-width:1180px; height:92vh; display:flex; flex-direction:column; padding:0; overflow:hidden;">
        <div style="padding:12px 18px; border-bottom:1px solid var(--border-color); display:flex; justify-content:space-between; align-items:center; gap:10px; background:var(--bg-card);">
          <div>
            <h3 style="margin:0; font-size:1.02rem;"><i class="fa-solid fa-file-circle-check" style="color:var(--primary);"></i> Lập Phiếu kiểm tra hồ sơ (Bản nhận xét / Comment Sheet)</h3>
            <div style="font-size:0.76rem; color:var(--text-muted);">Hồ sơ: <strong>${esc(doc?.document_number || doc?.name || '')}</strong></div>
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap;">
            <button type="button" id="cs-btn-save" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu phiếu</button>
            <button type="button" id="cs-btn-print" class="button button-outline button-sm" style="color:#dc2626; border-color:#fecaca;"><i class="fa-solid fa-file-pdf"></i> Xuất PDF / In</button>
            <button type="button" id="cs-btn-word" class="button button-outline button-sm" style="color:#0284c7; border-color:#7dd3fc;"><i class="fa-solid fa-file-word"></i> Xuất Word</button>
            <button type="button" id="cs-btn-close" class="button button-outline button-sm">Đóng</button>
          </div>
        </div>

        <div style="display:grid; grid-template-columns: 1.05fr 1fr; flex:1; overflow:hidden;">
          <!-- Cột trái: Nhập liệu -->
          <div style="padding:14px 18px; overflow-y:auto; border-right:1px solid var(--border-color); display:flex; flex-direction:column; gap:12px;">
            <div style="display:grid; grid-template-columns: 1fr 1fr; gap:8px;">
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Tên dự án (Header)</label><input type="text" id="cs-inp-prj" class="form-control" value="${esc(cs.projectTitle)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Địa điểm (Header)</label><input type="text" id="cs-inp-addr" class="form-control" value="${esc(cs.projectAddress)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Phụ trách</label><input type="text" id="cs-inp-pic" class="form-control" value="${esc(cs.picName)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Gửi tới</label><textarea id="cs-inp-sendto" class="form-control" rows="2">${esc(cs.sendTo)}</textarea></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Ngày ban hành</label><input type="date" id="cs-inp-issue" class="form-control" value="${esc(cs.issueDate)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Ngày yêu cầu phản hồi</label><input type="date" id="cs-inp-due" class="form-control" value="${esc(cs.replyDueDate)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Số tham chiếu</label><input type="text" id="cs-inp-ref" class="form-control" value="${esc(cs.refNo)}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Đơn vị đánh giá / Footer</label><input type="text" id="cs-inp-reviewer" class="form-control" value="${esc(cs.reviewerUnit)}"></div>
            </div>

            <div style="display:flex; gap:8px; flex-wrap:wrap; padding:8px; background:var(--bg-card-subtle); border-radius:8px; align-items:center;">
              <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.74rem;">
                <i class="fa-solid fa-image"></i> Logo Trái ${assets.leftLogo ? '✓' : ''}
                <input type="file" id="cs-file-left-logo" accept="image/*" style="display:none;">
              </label>
              <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.74rem;">
                <i class="fa-solid fa-image"></i> Logo Phải ${assets.rightLogo ? '✓' : ''}
                <input type="file" id="cs-file-right-logo" accept="image/*" style="display:none;">
              </label>
              <label class="button button-outline button-sm" style="margin:0; cursor:pointer; font-size:0.74rem;">
                <i class="fa-solid fa-signature"></i> Chữ ký Phụ trách ${assets.picSignature ? '✓' : ''}
                <input type="file" id="cs-file-sig" accept="image/*" style="display:none;">
              </label>
            </div>

            <div>
              <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
                <strong style="font-size:0.82rem;">Danh sách đệ trình (${cs.submissions.length})</strong>
                <button type="button" id="cs-add-sub" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm dòng</button>
              </div>
              <div style="display:flex; flex-direction:column; gap:6px;">
                ${cs.submissions.map((s, idx) => `
                  <div style="display:grid; grid-template-columns: 1.8fr 0.9fr 115px auto; gap:6px; align-items:center;">
                    <input type="text" class="form-control cs-sub-inp" data-idx="${idx}" data-f="title" value="${esc(s.title)}" placeholder="Tiêu đề / mã hồ sơ...">
                    <input type="text" class="form-control cs-sub-inp" data-idx="${idx}" data-f="sender" value="${esc(s.sender)}" placeholder="Bên gửi">
                    <input type="date" class="form-control cs-sub-inp" data-idx="${idx}" data-f="date" value="${esc(s.date)}">
                    <button type="button" class="button button-outline button-sm cs-del-sub" data-idx="${idx}" style="color:var(--danger); padding:4px 7px;">&times;</button>
                  </div>
                `).join('')}
              </div>
            </div>

            <div>
              <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:6px;">
                <strong style="font-size:0.82rem;">Các ý kiến nhận xét (${cs.comments.length})</strong>
                <button type="button" id="cs-add-cmt" class="button button-outline button-sm" style="padding:2px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm nhận xét</button>
              </div>
              <div style="display:flex; flex-direction:column; gap:8px;">
                ${cs.comments.map((c, idx) => `
                  <div style="padding:8px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card-subtle); display:flex; flex-direction:column; gap:6px;">
                    <div style="display:flex; justify-content:space-between; align-items:center;">
                      <strong style="font-size:0.76rem;">Mục #${idx + 1}</strong>
                      <button type="button" class="button button-outline button-sm cs-del-cmt" data-idx="${idx}" style="color:var(--danger); padding:2px 6px; font-size:0.72rem;">Xóa</button>
                    </div>
                    <textarea class="form-control cs-cmt-inp" data-idx="${idx}" data-f="comment" rows="3" placeholder="Nội dung ý kiến nhận xét...">${esc(c.comment)}</textarea>
                    <div style="display:grid; grid-template-columns: 1.3fr 1fr; gap:6px;">
                      <input type="text" class="form-control cs-cmt-inp" data-idx="${idx}" data-f="contractorReply" value="${esc(c.contractorReply)}" placeholder="Phản hồi của Nhà thầu">
                      <input type="text" class="form-control cs-cmt-inp" data-idx="${idx}" data-f="evaluation" value="${esc(c.evaluation)}" placeholder="Đánh giá (Đạt / Chưa đạt...)">
                    </div>
                  </div>
                `).join('')}
              </div>
            </div>

            <div style="display:grid; grid-template-columns: 2fr 1fr; gap:8px;">
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Kết luận &amp; Khuyến nghị</label><input type="text" id="cs-inp-conclusion" class="form-control" value="${esc(cs.conclusion || '')}"></div>
              <div class="form-group"><label class="form-label" style="font-size:0.78rem;">Đánh giá chung</label><input type="text" id="cs-inp-concl-st" class="form-control" value="${esc(cs.conclusionStatus || '')}" placeholder="VD: Yêu cầu chỉnh sửa"></div>
            </div>
          </div>

          <!-- Cột phải: Xem trước trang A4 -->
          <div style="padding:16px; overflow:auto; background:#e2e8f0; display:flex; justify-content:center;">
            <div id="cs-preview-sheet" style="width:210mm; min-height:297mm; background:#fff; padding:14mm 15mm; box-shadow:0 8px 24px rgba(0,0,0,0.18);">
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
      cs.projectTitle = modal.querySelector('#cs-inp-prj').value;
      cs.projectAddress = modal.querySelector('#cs-inp-addr').value;
      cs.picName = modal.querySelector('#cs-inp-pic').value;
      cs.sendTo = modal.querySelector('#cs-inp-sendto').value;
      cs.issueDate = modal.querySelector('#cs-inp-issue').value;
      cs.replyDueDate = modal.querySelector('#cs-inp-due').value;
      cs.refNo = modal.querySelector('#cs-inp-ref').value;
      cs.reviewerUnit = modal.querySelector('#cs-inp-reviewer').value;
      cs.conclusion = modal.querySelector('#cs-inp-conclusion').value;
      cs.conclusionStatus = modal.querySelector('#cs-inp-concl-st').value;
      assets.defaultPicName = cs.picName;
      saveAssets(assets);
      refreshPreview();
    };

    ['#cs-inp-prj', '#cs-inp-addr', '#cs-inp-pic', '#cs-inp-sendto', '#cs-inp-issue', '#cs-inp-due', '#cs-inp-ref', '#cs-inp-reviewer', '#cs-inp-conclusion', '#cs-inp-concl-st'].forEach((s) => {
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
      cs.submissions.push({ title: '', sender: contract?.party_b || '', date: recDateIso });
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

    modal.querySelector('#cs-btn-close')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#cs-btn-save')?.addEventListener('click', async () => {
      syncInputs();
      if (typeof onSaveDoc === 'function') await onSaveDoc(cs);
      window.showToast?.('Đã lưu Phiếu kiểm tra hồ sơ!', 'success');
    });
    modal.querySelector('#cs-btn-print')?.addEventListener('click', () => {
      syncInputs();
      const body = buildCommentSheetPrintableHtml(cs, assets);
      const w = window.open('', '_blank', 'width=900,height=760');
      if (!w) return;
      w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title>Bản nhận xét - ${esc(cs.refNo)}</title><style>@page{size:A4;margin:13mm 14mm;}body{margin:0;}</style></head><body>${body}</body></html>`);
      w.document.close();
      w.focus();
      setTimeout(() => w.print(), 250);
    });
    modal.querySelector('#cs-btn-word')?.addEventListener('click', () => {
      syncInputs();
      const body = buildCommentSheetPrintableHtml(cs, assets);
      const html = `<!DOCTYPE html><html xmlns:o='urn:schemas-microsoft-com:office:office' xmlns:w='urn:schemas-microsoft-com:office:word'><head><meta charset='utf-8'></head><body>${body}</body></html>`;
      const blob = new Blob(['\ufeff', html], { type: 'application/msword' });
      const a = document.createElement('a');
      a.href = URL.createObjectURL(blob);
      a.download = `Ban_nhan_xet_${(cs.refNo || 'HS').replace(/[^a-zA-Z0-9_-]/g, '_')}.doc`;
      a.click();
      setTimeout(() => URL.revokeObjectURL(a.href), 1500);
    });
  };

  document.body.appendChild(modal);
  renderModal();
}
