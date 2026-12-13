/**
 * PDF Note & Signature (Ký nháy) Annotator
 * Cho phép mở file PDF, thêm Note văn bản & vị trí Ký nháy / Chữ ký vào bất kỳ vị trí nào trên từng trang,
 * hỗ trợ kéo thả, đổi kích thước, nhân bản ký nháy sang mọi trang và xuất ra file PDF mới.
 */

const PDFJS_CDN = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.min.js';
const PDFJS_WORKER_CDN = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const PDFLIB_CDN = 'https://cdnjs.cloudflare.com/ajax/libs/pdf-lib/1.17.1/pdf-lib.min.js';

function loadScriptOnce(src, attr) {
  return new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[data-pdf-lib="${attr}"]`);
    if (existing) {
      if (existing.getAttribute('data-loaded') === '1') {
        resolve();
        return;
      }
      existing.addEventListener('load', () => resolve(), { once: true });
      existing.addEventListener('error', () => reject(new Error(`Không tải được ${src}`)), { once: true });
      return;
    }
    const s = document.createElement('script');
    s.src = src;
    s.async = true;
    s.setAttribute('data-pdf-lib', attr);
    s.onload = () => {
      s.setAttribute('data-loaded', '1');
      resolve();
    };
    s.onerror = () => reject(new Error(`Không tải được ${src} từ CDN`));
    document.head.appendChild(s);
  });
}

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;')
    .replace(/'/g, '&#39;');
}

export class PdfAnnotatorTool {
  constructor(officeMgr) {
    this.office = officeMgr;
    this.fileName = '';
    this.pdfBytes = null; // Uint8Array gốc
    this.numPages = 0;
    this.zoom = 1.15;
    this.toolMode = 'select'; // 'select' | 'note' | 'initial'
    this.annotations = []; // { id, page, type: 'note'|'initial_box'|'initial_sig', xPct, yPct, wPct, hPct, text, bgColor, textColor, sigDataUrl, signerName }
    this.selectedId = null;
    this.nextId = 1;
    this.pdfDoc = null;
    this.pageSizes = []; // [{ width, height }] theo PDF points
    this.customSigDataUrl = '';
    this.selectedSignerKey = 'placeholder';
  }

  async ensureLibs() {
    await loadScriptOnce(PDFJS_CDN, 'pdfjs');
    if (window.pdfjsLib && !this._workerReady) {
      try {
        const res = await fetch(PDFJS_WORKER_CDN);
        if (res.ok) {
          const blob = await res.blob();
          this._workerBlobUrl = URL.createObjectURL(blob);
          window.pdfjsLib.GlobalWorkerOptions.workerSrc = this._workerBlobUrl;
          this._workerReady = true;
        }
      } catch (_) {
        this._useDisableWorker = true;
      }
    }
    await loadScriptOnce(PDFLIB_CDN, 'pdflib');
    if (!window.pdfjsLib || !window.PDFLIB) {
      throw new Error('Không khởi tạo được thư viện đọc/ghi PDF');
    }
  }

  getAvailableSigners() {
    const list = [];
    const data = this.office?.data || {};
    const sig = data.settings?.signers || {};
    if (sig.directorSig) list.push({ key: 'signer:director', name: sig.directorName || 'Trưởng ban ĐHDA', dataUrl: sig.directorSig });
    if (sig.deptHeadSig) list.push({ key: 'signer:deptHead', name: sig.deptHeadName || 'Trưởng ban ĐT&QLDA', dataUrl: sig.deptHeadSig });
    if (sig.hrSig) list.push({ key: 'signer:hr', name: sig.hrName || 'Phòng NS & QHCC', dataUrl: sig.hrSig });
    if (sig.preparerSig) list.push({ key: 'signer:preparer', name: sig.preparerName || 'Người lập', dataUrl: sig.preparerSig });

    (data.employees || []).forEach((emp) => {
      const empSig = emp.signature || data.empSignatures?.[emp.id];
      if (empSig) {
        list.push({ key: `emp:${emp.id}`, name: emp.name, dataUrl: empSig });
      }
    });
    if (this.customSigDataUrl) {
      list.unshift({ key: 'custom', name: 'Chữ ký vừa tải / vẽ', dataUrl: this.customSigDataUrl });
    }
    return list;
  }

  render(container) {
    if (!container) return;
    const signers = this.getAvailableSigners();
    const selectedAnn = this.annotations.find((a) => a.id === this.selectedId) || null;

    container.innerHTML = `
      <div class="office-card" style="padding: 14px 16px;">
        <div style="display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; padding-bottom: 12px; border-bottom: 1px solid var(--border-color);">
          <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 8px;">
            <label class="button button-primary button-sm" style="cursor: pointer; margin: 0;">
              <i class="fa-solid fa-file-arrow-up"></i> ${this.fileName ? 'Đổi file PDF' : 'Chọn file PDF'}
              <input type="file" id="pdf-ann-file-input" accept="application/pdf,.pdf" style="display: none;">
            </label>
            ${this.fileName ? `<span style="font-size: 0.82rem; font-weight: 700; color: var(--text-main);"><i class="fa-regular fa-file-pdf" style="color: #dc2626;"></i> ${escapeHtml(this.fileName)} (${this.numPages} trang)</span>` : `<span style="font-size: 0.8rem; color: var(--text-muted);">Hỗ trợ thêm ghi chú (Note) & vị trí ký nháy trên mọi trang PDF</span>`}
          </div>

          <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 6px;">
            <div style="display: inline-flex; border: 1px solid var(--border-color); border-radius: 7px; overflow: hidden; background: var(--bg-card);">
              <button type="button" class="button button-sm pdf-ann-mode-btn" data-mode="select" style="border: none; border-radius: 0; ${this.toolMode === 'select' ? 'background: #2563eb; color: #fff;' : 'background: transparent; color: var(--text-main);'}">
                <i class="fa-solid fa-arrow-pointer"></i> Di chuyển
              </button>
              <button type="button" class="button button-sm pdf-ann-mode-btn" data-mode="note" style="border: none; border-left: 1px solid var(--border-color); border-radius: 0; ${this.toolMode === 'note' ? 'background: #d97706; color: #fff;' : 'background: transparent; color: var(--text-main);'}">
                <i class="fa-solid fa-note-sticky"></i> Thêm Note
              </button>
              <button type="button" class="button button-sm pdf-ann-mode-btn" data-mode="initial" style="border: none; border-left: 1px solid var(--border-color); border-radius: 0; ${this.toolMode === 'initial' ? 'background: #059669; color: #fff;' : 'background: transparent; color: var(--text-main);'}">
                <i class="fa-solid fa-signature"></i> Vị trí Ký nháy
              </button>
            </div>

            <select id="pdf-ann-zoom" class="button button-outline button-sm" style="padding: 4px 8px;">
              <option value="0.85" ${this.zoom === 0.85 ? 'selected' : ''}>Zoom 85%</option>
              <option value="1" ${this.zoom === 1 ? 'selected' : ''}>Zoom 100%</option>
              <option value="1.15" ${this.zoom === 1.15 ? 'selected' : ''}>Zoom 115%</option>
              <option value="1.35" ${this.zoom === 1.35 ? 'selected' : ''}>Zoom 135%</option>
            </select>

            <button type="button" id="pdf-ann-export-btn" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;" ${!this.pdfBytes ? 'disabled' : ''}>
              <i class="fa-solid fa-download"></i> Xuất file PDF
            </button>
          </div>
        </div>

        <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 10px; padding: 9px 12px; margin-top: 10px; background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 8px; font-size: 0.8rem;">
          <span style="font-weight: 700; color: var(--text-main);"><i class="fa-solid fa-pen-nib" style="color: #059669;"></i> Mẫu Ký nháy:</span>
          <select id="pdf-ann-signer-sel" style="padding: 4px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); max-width: 260px;">
            <option value="placeholder" ${this.selectedSignerKey === 'placeholder' ? 'selected' : ''}>Khung nhắc "Vị trí ký nháy"</option>
            ${signers.map((s) => `<option value="${escapeHtml(s.key)}" ${this.selectedSignerKey === s.key ? 'selected' : ''}>Chữ ký: ${escapeHtml(s.name)}</option>`).join('')}
          </select>
          <button type="button" id="pdf-ann-draw-sig-btn" class="button button-outline button-sm" style="padding: 4px 10px;">
            <i class="fa-solid fa-paintbrush"></i> Vẽ chữ ký nháy
          </button>
          <label class="button button-outline button-sm" style="padding: 4px 10px; cursor: pointer; margin: 0;">
            <i class="fa-regular fa-image"></i> Tải ảnh chữ ký
            <input type="file" id="pdf-ann-sig-upload" accept="image/*" style="display: none;">
          </label>
          <span style="color: var(--text-muted); font-size: 0.76rem; margin-left: auto;">
            ${this.toolMode === 'note' ? '💡 Click lên trang PDF để đặt hộp Ghi chú (Note).' : this.toolMode === 'initial' ? '💡 Click lên trang PDF để đặt vị trí Ký nháy.' : '💡 Kéo thả để di chuyển, kéo góc dưới phải để đổi kích thước.'}
          </span>
        </div>

        <div style="display: grid; grid-template-columns: minmax(0, 1fr) 290px; gap: 14px; margin-top: 12px; align-items: start;">
          <!-- Khung xem các trang PDF -->
          <div id="pdf-ann-viewer" style="background: #cbd5e1; border-radius: 8px; padding: 16px; min-height: 520px; max-height: 75vh; overflow: auto; display: flex; flex-direction: column; align-items: center; gap: 16px;">
            ${!this.pdfBytes ? `
              <div style="margin: auto; text-align: center; color: #334155; background: rgba(255,255,255,0.9); padding: 36px 28px; border-radius: 12px; max-width: 440px;">
                <i class="fa-regular fa-file-pdf" style="font-size: 2.8rem; color: #dc2626; margin-bottom: 10px;"></i>
                <div style="font-weight: 700; font-size: 1rem; margin-bottom: 6px;">Chưa có file PDF nào được mở</div>
                <div style="font-size: 0.82rem; color: #64748b; margin-bottom: 14px;">Chọn file PDF để thêm Note ghi chú, đánh dấu vị trí ký nháy hoặc chèn chữ ký nháy trực tiếp lên từng trang.</div>
                <label class="button button-primary button-sm" style="cursor: pointer;">
                  <i class="fa-solid fa-folder-open"></i> Chọn file PDF từ máy
                  <input type="file" id="pdf-ann-empty-input" accept="application/pdf,.pdf" style="display: none;">
                </label>
              </div>
            ` : '<div id="pdf-ann-pages-host" style="display: flex; flex-direction: column; gap: 16px; align-items: center;"></div>'}
          </div>

          <!-- Bảng thuộc tính & danh sách Note / Ký nháy -->
          <div style="border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); padding: 12px; display: flex; flex-direction: column; gap: 10px; max-height: 75vh; overflow-y: auto;">
            <div style="font-weight: 700; font-size: 0.86rem; display: flex; justify-content: space-between; align-items: center;">
              <span><i class="fa-solid fa-list-ul"></i> Danh sách (${this.annotations.length})</span>
              ${this.annotations.length > 0 ? `<button type="button" id="pdf-ann-clear-all" class="button button-outline button-sm" style="padding: 2px 7px; font-size: 0.72rem; color: #dc2626; border-color: #fecaca;">Xóa hết</button>` : ''}
            </div>

            ${selectedAnn ? this.renderInspectorHtml(selectedAnn) : `
              <div style="font-size: 0.78rem; color: var(--text-muted); padding: 10px; background: var(--bg-card-subtle); border-radius: 6px;">
                Chọn một Note hoặc Vị trí ký nháy trên trang PDF (hoặc bấm vào mục bên dưới) để chỉnh sửa nội dung / nhân bản sang các trang khác.
              </div>
            `}

            <div style="display: flex; flex-direction: column; gap: 6px;">
              ${this.annotations.map((ann, idx) => {
                const isSel = ann.id === this.selectedId;
                const badge = ann.type === 'note' ? '📝 Note' : (ann.type === 'initial_sig' ? '✍️ Chữ ký nháy' : '📌 Vị trí ký nháy');
                return `
                  <div class="pdf-ann-list-item" data-ann-id="${ann.id}" style="padding: 7px 9px; border-radius: 6px; border: 1.5px solid ${isSel ? '#2563eb' : 'var(--border-color)'}; background: ${isSel ? 'rgba(37, 99, 235, 0.06)' : 'var(--bg-card-subtle)'}; cursor: pointer; font-size: 0.78rem;">
                    <div style="display: flex; justify-content: space-between; align-items: center; font-weight: 700;">
                      <span>#${idx + 1} ${badge} — Trang ${ann.page}</span>
                      <button type="button" class="pdf-ann-del-item" data-del-id="${ann.id}" style="border: none; background: transparent; color: #dc2626; cursor: pointer; padding: 0 3px;" title="Xóa"><i class="fa-solid fa-xmark"></i></button>
                    </div>
                    ${ann.text ? `<div style="color: var(--text-muted); margin-top: 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escapeHtml(ann.text)}</div>` : ''}
                  </div>
                `;
              }).join('')}
            </div>
          </div>
        </div>
      </div>
    `;

    this.bindEvents(container);
    if (this.pdfBytes) {
      this.renderPdfPages(container);
    }
  }

  renderInspectorHtml(ann) {
    const isNote = ann.type === 'note';
    return `
      <div style="padding: 10px; border-radius: 7px; border: 1px solid #bfdbfe; background: #eff6ff; display: flex; flex-direction: column; gap: 8px; font-size: 0.8rem;">
        <div style="font-weight: 700; color: #1e40af; display: flex; justify-content: space-between; align-items: center;">
          <span>${isNote ? 'Chỉnh sửa Note' : 'Chỉnh sửa Ký nháy'} (Trang ${ann.page})</span>
          <button type="button" id="pdf-ann-del-selected" style="border: none; background: transparent; color: #dc2626; cursor: pointer;" title="Xóa mục này"><i class="fa-solid fa-trash-can"></i></button>
        </div>

        ${(isNote || ann.type === 'initial_box') ? `
          <div>
            <label style="display: block; font-size: 0.74rem; font-weight: 600; color: #334155; margin-bottom: 3px;">Nội dung hiển thị:</label>
            <textarea id="pdf-ann-edit-text" rows="2" style="width: 100%; padding: 5px 7px; border: 1px solid #cbd5e1; border-radius: 5px; font-size: 0.8rem;">${escapeHtml(ann.text || '')}</textarea>
          </div>
        ` : ''}

        ${isNote ? `
          <div style="display: grid; grid-template-columns: 1fr 1fr; gap: 6px;">
            <div>
              <label style="display: block; font-size: 0.72rem; font-weight: 600; color: #334155;">Màu nền:</label>
              <select id="pdf-ann-edit-bg" style="width: 100%; padding: 4px; border: 1px solid #cbd5e1; border-radius: 5px; font-size: 0.76rem;">
                <option value="#fef08a" ${ann.bgColor === '#fef08a' ? 'selected' : ''}>Vàng nhạt</option>
                <option value="#dbeafe" ${ann.bgColor === '#dbeafe' ? 'selected' : ''}>Xanh dương</option>
                <option value="#dcfce7" ${ann.bgColor === '#dcfce7' ? 'selected' : ''}>Xanh lá</option>
                <option value="#fee2e2" ${ann.bgColor === '#fee2e2' ? 'selected' : ''}>Đỏ nhạt</option>
                <option value="transparent" ${ann.bgColor === 'transparent' ? 'selected' : ''}>Trong suốt</option>
              </select>
            </div>
            <div>
              <label style="display: block; font-size: 0.72rem; font-weight: 600; color: #334155;">Màu chữ:</label>
              <select id="pdf-ann-edit-color" style="width: 100%; padding: 4px; border: 1px solid #cbd5e1; border-radius: 5px; font-size: 0.76rem;">
                <option value="#1e293b" ${ann.textColor === '#1e293b' ? 'selected' : ''}>Đen</option>
                <option value="#dc2626" ${ann.textColor === '#dc2626' ? 'selected' : ''}>Đỏ</option>
                <option value="#1d4ed8" ${ann.textColor === '#1d4ed8' ? 'selected' : ''}>Xanh dương</option>
              </select>
            </div>
          </div>
        ` : `
          <button type="button" id="pdf-ann-clone-all-pages" class="button button-outline button-sm" style="width: 100%; background: #fff; color: #047857; border-color: #a7f3d0;">
            <i class="fa-solid fa-clone"></i> Áp dụng ký nháy cho tất cả ${this.numPages} trang
          </button>
        `}
      </div>
    `;
  }

  bindEvents(container) {
    const handleFileChange = async (file) => {
      if (!file) return;
      try {
        await this.ensureLibs();
        const buf = await file.arrayBuffer();
        this.pdfBytes = new Uint8Array(buf);
        this.fileName = file.name;
        this.annotations = [];
        this.selectedId = null;
        try {
          this.pdfDoc = await window.pdfjsLib.getDocument({
            data: this.pdfBytes.slice(),
            disableWorker: Boolean(this._useDisableWorker),
          }).promise;
        } catch (workerErr) {
          this._useDisableWorker = true;
          this.pdfDoc = await window.pdfjsLib.getDocument({
            data: this.pdfBytes.slice(),
            disableWorker: true,
          }).promise;
        }
        this.numPages = this.pdfDoc.numPages;
        this.pageSizes = [];
        for (let p = 1; p <= this.numPages; p += 1) {
          const page = await this.pdfDoc.getPage(p);
          const vp = page.getViewport({ scale: 1 });
          this.pageSizes.push({ width: vp.width, height: vp.height });
        }
        this.render(container);
      } catch (err) {
        console.error('Lỗi mở file PDF:', err);
        this.office?.showToast?.(`Không mở được file PDF: ${err.message || err}`, 'error');
      }
    };

    container.querySelector('#pdf-ann-file-input')?.addEventListener('change', (e) => handleFileChange(e.target.files?.[0]));
    container.querySelector('#pdf-ann-empty-input')?.addEventListener('change', (e) => handleFileChange(e.target.files?.[0]));

    container.querySelectorAll('.pdf-ann-mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.toolMode = btn.getAttribute('data-mode') || 'select';
        this.render(container);
      });
    });

    container.querySelector('#pdf-ann-zoom')?.addEventListener('change', (e) => {
      this.zoom = Number(e.target.value) || 1.15;
      this.render(container);
    });

    container.querySelector('#pdf-ann-signer-sel')?.addEventListener('change', (e) => {
      this.selectedSignerKey = e.target.value;
    });

    container.querySelector('#pdf-ann-sig-upload')?.addEventListener('change', (e) => {
      const f = e.target.files?.[0];
      if (!f) return;
      const reader = new FileReader();
      reader.onload = () => {
        this.customSigDataUrl = String(reader.result || '');
        this.selectedSignerKey = 'custom';
        this.toolMode = 'initial';
        this.render(container);
      };
      reader.readAsDataURL(f);
    });

    container.querySelector('#pdf-ann-draw-sig-btn')?.addEventListener('click', () => {
      this.openSignaturePadModal((dataUrl) => {
        this.customSigDataUrl = dataUrl;
        this.selectedSignerKey = 'custom';
        this.toolMode = 'initial';
        this.render(container);
      });
    });

    container.querySelector('#pdf-ann-clear-all')?.addEventListener('click', () => {
      this.annotations = [];
      this.selectedId = null;
      this.render(container);
    });

    container.querySelector('#pdf-ann-del-selected')?.addEventListener('click', () => {
      this.annotations = this.annotations.filter((a) => a.id !== this.selectedId);
      this.selectedId = null;
      this.render(container);
    });

    container.querySelectorAll('.pdf-ann-del-item').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const id = Number(btn.getAttribute('data-del-id'));
        this.annotations = this.annotations.filter((a) => a.id !== id);
        if (this.selectedId === id) this.selectedId = null;
        this.render(container);
      });
    });

    container.querySelectorAll('.pdf-ann-list-item').forEach((el) => {
      el.addEventListener('click', () => {
        const id = Number(el.getAttribute('data-ann-id'));
        this.selectedId = id;
        const ann = this.annotations.find((a) => a.id === id);
        this.render(container);
        if (ann) {
          setTimeout(() => {
            container.querySelector(`[data-pdf-page="${ann.page}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
          }, 50);
        }
      });
    });

    container.querySelector('#pdf-ann-edit-text')?.addEventListener('input', (e) => {
      const ann = this.annotations.find((a) => a.id === this.selectedId);
      if (!ann) return;
      ann.text = e.target.value;
      const ov = container.querySelector(`.pdf-ann-overlay-item[data-ann-id="${ann.id}"] .pdf-ann-text-view`);
      if (ov) ov.textContent = ann.text;
    });

    container.querySelector('#pdf-ann-edit-bg')?.addEventListener('change', (e) => {
      const ann = this.annotations.find((a) => a.id === this.selectedId);
      if (!ann) return;
      ann.bgColor = e.target.value;
      this.render(container);
    });

    container.querySelector('#pdf-ann-edit-color')?.addEventListener('change', (e) => {
      const ann = this.annotations.find((a) => a.id === this.selectedId);
      if (!ann) return;
      ann.textColor = e.target.value;
      this.render(container);
    });

    container.querySelector('#pdf-ann-clone-all-pages')?.addEventListener('click', () => {
      const src = this.annotations.find((a) => a.id === this.selectedId);
      if (!src) return;
      let added = 0;
      for (let p = 1; p <= this.numPages; p += 1) {
        if (p === src.page) continue;
        this.annotations.push({ ...src, id: this.nextId++, page: p });
        added += 1;
      }
      this.office?.showToast?.(`Đã nhân bản vị trí ký nháy sang ${added} trang còn lại!`, 'success');
      this.render(container);
    });

    container.querySelector('#pdf-ann-export-btn')?.addEventListener('click', () => {
      this.exportAnnotatedPdf(container);
    });
  }

  async renderPdfPages(container) {
    const host = container.querySelector('#pdf-ann-pages-host');
    if (!host || !this.pdfDoc) return;
    host.innerHTML = '';

    for (let p = 1; p <= this.numPages; p += 1) {
      const page = await this.pdfDoc.getPage(p);
      const vp = page.getViewport({ scale: this.zoom });

      const wrap = document.createElement('div');
      wrap.setAttribute('data-pdf-page', String(p));
      wrap.style.cssText = `position: relative; width: ${vp.width}px; height: ${vp.height}px; background: #fff; box-shadow: 0 4px 16px rgba(15,23,42,0.2); user-select: none; cursor: ${this.toolMode === 'select' ? 'default' : 'crosshair'};`;

      const canvas = document.createElement('canvas');
      canvas.width = Math.floor(vp.width * window.devicePixelRatio);
      canvas.height = Math.floor(vp.height * window.devicePixelRatio);
      canvas.style.cssText = `width: ${vp.width}px; height: ${vp.height}px; display: block;`;
      wrap.appendChild(canvas);

      const ctx = canvas.getContext('2d');
      ctx.setTransform(window.devicePixelRatio, 0, 0, window.devicePixelRatio, 0, 0);
      await page.render({ canvasContext: ctx, viewport: vp }).promise;

      const pageBadge = document.createElement('div');
      pageBadge.style.cssText = 'position: absolute; top: 6px; left: 8px; background: rgba(15,23,42,0.65); color: #fff; font-size: 11px; padding: 2px 7px; border-radius: 4px; pointer-events: none;';
      pageBadge.textContent = `Trang ${p}/${this.numPages}`;
      wrap.appendChild(pageBadge);

      // Click đặt Note hoặc Vị trí ký nháy
      wrap.addEventListener('click', (e) => {
        if (this.toolMode === 'select') return;
        if (e.target.closest('.pdf-ann-overlay-item')) return;
        const rect = wrap.getBoundingClientRect();
        const xPct = Math.max(0, Math.min(82, ((e.clientX - rect.left) / rect.width) * 100));
        const yPct = Math.max(0, Math.min(88, ((e.clientY - rect.top) / rect.height) * 100));

        if (this.toolMode === 'note') {
          const ann = {
            id: this.nextId++,
            page: p,
            type: 'note',
            xPct,
            yPct,
            wPct: 24,
            hPct: 7,
            text: 'Ghi chú...',
            bgColor: '#fef08a',
            textColor: '#1e293b',
          };
          this.annotations.push(ann);
          this.selectedId = ann.id;
          this.toolMode = 'select';
          this.render(container);
        } else if (this.toolMode === 'initial') {
          const signers = this.getAvailableSigners();
          const chosen = signers.find((s) => s.key === this.selectedSignerKey);
          const ann = chosen
            ? {
                id: this.nextId++,
                page: p,
                type: 'initial_sig',
                xPct,
                yPct,
                wPct: 14,
                hPct: 6,
                sigDataUrl: chosen.dataUrl,
                signerName: chosen.name,
                text: `Ký nháy (${chosen.name})`,
              }
            : {
                id: this.nextId++,
                page: p,
                type: 'initial_box',
                xPct,
                yPct,
                wPct: 16,
                hPct: 5.5,
                text: 'Vị trí ký nháy',
                bgColor: '#ecfdf5',
                textColor: '#047857',
              };
          this.annotations.push(ann);
          this.selectedId = ann.id;
          this.toolMode = 'select';
          this.render(container);
        }
      });

      this.renderPageOverlays(wrap, p, container);
      host.appendChild(wrap);
    }
  }

  renderPageOverlays(wrap, pageNum, container) {
    const pageAnns = this.annotations.filter((a) => a.page === pageNum);
    pageAnns.forEach((ann) => {
      const isSel = ann.id === this.selectedId;
      const box = document.createElement('div');
      box.className = 'pdf-ann-overlay-item';
      box.setAttribute('data-ann-id', String(ann.id));
      box.style.cssText = `
        position: absolute;
        left: ${ann.xPct}%;
        top: ${ann.yPct}%;
        width: ${ann.wPct}%;
        height: ${ann.hPct}%;
        box-sizing: border-box;
        cursor: move;
        border: ${isSel ? '2px solid #2563eb' : (ann.type === 'initial_box' ? '1.5px dashed #059669' : (ann.type === 'note' ? '1px solid rgba(180, 83, 9, 0.45)' : '1px dashed rgba(37, 99, 235, 0.35)'))};
        border-radius: 4px;
        background: ${ann.type === 'initial_sig' ? 'transparent' : (ann.bgColor || '#fef08a')};
        color: ${ann.textColor || '#1e293b'};
        padding: ${ann.type === 'initial_sig' ? '2px' : '4px 6px'};
        display: flex;
        align-items: center;
        justify-content: ${ann.type === 'note' ? 'flex-start' : 'center'};
        font-size: 12px;
        font-weight: ${ann.type === 'initial_box' ? '700' : '600'};
        line-height: 1.25;
        overflow: hidden;
        z-index: ${isSel ? '20' : '10'};
      `;

      if (ann.type === 'initial_sig' && ann.sigDataUrl) {
        const img = document.createElement('img');
        img.src = ann.sigDataUrl;
        img.alt = ann.signerName || 'Ký nháy';
        img.style.cssText = 'width: 100%; height: 100%; object-fit: contain; pointer-events: none;';
        box.appendChild(img);
      } else {
        const txt = document.createElement('div');
        txt.className = 'pdf-ann-text-view';
        txt.style.cssText = 'width: 100%; word-break: break-word; white-space: pre-wrap; pointer-events: none;';
        txt.textContent = ann.text || '';
        box.appendChild(txt);
      }

      const handle = document.createElement('div');
      handle.style.cssText = 'position: absolute; right: 0; bottom: 0; width: 10px; height: 10px; background: #2563eb; cursor: nwse-resize; border-top-left-radius: 3px;';
      handle.style.display = isSel ? 'block' : 'none';
      box.appendChild(handle);

      box.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        if (this.selectedId !== ann.id) {
          this.selectedId = ann.id;
        }
        const wrapRect = wrap.getBoundingClientRect();
        const startX = e.clientX;
        const startY = e.clientY;
        const origXPct = ann.xPct;
        const origYPct = ann.yPct;
        const origWPct = ann.wPct;
        const origHPct = ann.hPct;
        const isResize = e.target === handle;

        const onMove = (ev) => {
          const dxPct = ((ev.clientX - startX) / wrapRect.width) * 100;
          const dyPct = ((ev.clientY - startY) / wrapRect.height) * 100;
          if (isResize) {
            ann.wPct = Math.max(5, Math.min(100 - origXPct, origWPct + dxPct));
            ann.hPct = Math.max(2.5, Math.min(100 - origYPct, origHPct + dyPct));
            box.style.width = `${ann.wPct}%`;
            box.style.height = `${ann.hPct}%`;
          } else {
            ann.xPct = Math.max(0, Math.min(100 - ann.wPct, origXPct + dxPct));
            ann.yPct = Math.max(0, Math.min(100 - ann.hPct, origYPct + dyPct));
            box.style.left = `${ann.xPct}%`;
            box.style.top = `${ann.yPct}%`;
          }
        };

        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          this.render(container);
        };

        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      });

      wrap.appendChild(box);
    });
  }

  openSignaturePadModal(onSave) {
    document.getElementById('pdf-sig-pad-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'pdf-sig-pad-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '11600';
    modal.innerHTML = `
      <div style="background: #fff; color: #0f172a; border-radius: 12px; width: 92%; max-width: 440px; border: 1px solid #e2e8f0; box-shadow: 0 20px 44px rgba(15,23,42,0.28); overflow: hidden;">
        <div style="padding: 12px 16px; background: #f8fafc; border-bottom: 1px solid #e2e8f0; display: flex; justify-content: space-between; align-items: center;">
          <strong style="font-size: 0.95rem;"><i class="fa-solid fa-signature" style="color: #059669;"></i> Vẽ chữ ký nháy</strong>
          <button type="button" id="sig-pad-close" style="border: none; background: transparent; cursor: pointer; font-size: 1rem; color: #64748b;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div style="padding: 14px 16px;">
          <canvas id="sig-pad-canvas" width="400" height="180" style="width: 100%; height: 180px; border: 1.5px dashed #94a3b8; border-radius: 8px; background: #fff; cursor: crosshair; touch-action: none;"></canvas>
          <div style="font-size: 0.75rem; color: #64748b; margin-top: 6px;">Ký trực tiếp bằng chuột hoặc cảm ứng vào khung trên (nền trong suốt khi chèn lên PDF).</div>
        </div>
        <div style="padding: 10px 16px; background: #f8fafc; border-top: 1px solid #e2e8f0; display: flex; justify-content: space-between;">
          <button type="button" id="sig-pad-clear" class="button button-outline button-sm">Xóa vẽ lại</button>
          <div style="display: flex; gap: 8px;">
            <button type="button" id="sig-pad-cancel" class="button button-outline button-sm">Hủy</button>
            <button type="button" id="sig-pad-save" class="button button-primary button-sm">Dùng chữ ký này</button>
          </div>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    const canvas = modal.querySelector('#sig-pad-canvas');
    const ctx = canvas.getContext('2d');
    ctx.strokeStyle = '#0f172a';
    ctx.lineWidth = 2.6;
    ctx.lineCap = 'round';
    ctx.lineJoin = 'round';

    let drawing = false;
    const getPt = (ev) => {
      const rect = canvas.getBoundingClientRect();
      const clientX = ev.touches ? ev.touches[0].clientX : ev.clientX;
      const clientY = ev.touches ? ev.touches[0].clientY : ev.clientY;
      return {
        x: ((clientX - rect.left) / rect.width) * canvas.width,
        y: ((clientY - rect.top) / rect.height) * canvas.height,
      };
    };

    const start = (ev) => {
      drawing = true;
      const p = getPt(ev);
      ctx.beginPath();
      ctx.moveTo(p.x, p.y);
    };
    const move = (ev) => {
      if (!drawing) return;
      ev.preventDefault();
      const p = getPt(ev);
      ctx.lineTo(p.x, p.y);
      ctx.stroke();
    };
    const end = () => {
      drawing = false;
    };

    canvas.addEventListener('mousedown', start);
    canvas.addEventListener('mousemove', move);
    window.addEventListener('mouseup', end);
    canvas.addEventListener('touchstart', start, { passive: false });
    canvas.addEventListener('touchmove', move, { passive: false });
    window.addEventListener('touchend', end);

    const close = () => {
      window.removeEventListener('mouseup', end);
      window.removeEventListener('touchend', end);
      modal.remove();
    };
    modal.querySelector('#sig-pad-close')?.addEventListener('click', close);
    modal.querySelector('#sig-pad-cancel')?.addEventListener('click', close);
    modal.querySelector('#sig-pad-clear')?.addEventListener('click', () => ctx.clearRect(0, 0, canvas.width, canvas.height));
    modal.querySelector('#sig-pad-save')?.addEventListener('click', () => {
      const dataUrl = canvas.toDataURL('image/png');
      close();
      onSave?.(dataUrl);
    });
  }

  renderTextAnnotationToPng(ann, pxWidth, pxHeight) {
    const scale = 2;
    const c = document.createElement('canvas');
    c.width = Math.max(40, Math.round(pxWidth * scale));
    c.height = Math.max(24, Math.round(pxHeight * scale));
    const ctx = c.getContext('2d');
    ctx.scale(scale, scale);

    if (ann.bgColor && ann.bgColor !== 'transparent') {
      ctx.fillStyle = ann.bgColor;
      ctx.fillRect(0, 0, pxWidth, pxHeight);
    }

    if (ann.type === 'initial_box') {
      ctx.strokeStyle = '#059669';
      ctx.lineWidth = 1.5;
      ctx.setLineDash([4, 3]);
      ctx.strokeRect(1, 1, pxWidth - 2, pxHeight - 2);
      ctx.setLineDash([]);
    } else if (ann.type === 'note') {
      ctx.strokeStyle = 'rgba(180, 83, 9, 0.45)';
      ctx.lineWidth = 1;
      ctx.strokeRect(0.5, 0.5, pxWidth - 1, pxHeight - 1);
    }

    ctx.fillStyle = ann.textColor || '#1e293b';
    const fontSize = 12;
    ctx.font = `${ann.type === 'initial_box' ? 'bold ' : '600 '}${fontSize}px Arial, sans-serif`;
    ctx.textBaseline = 'top';

    const lines = [];
    const padX = 6;
    const maxW = Math.max(20, pxWidth - padX * 2);
    String(ann.text || '').split(/\r?\n/).forEach((para) => {
      const words = para.split(' ');
      let cur = '';
      words.forEach((w) => {
        const test = cur ? `${cur} ${w}` : w;
        if (ctx.measureText(test).width > maxW && cur) {
          lines.push(cur);
          cur = w;
        } else {
          cur = test;
        }
      });
      lines.push(cur);
    });

    const lineHeight = 15;
    if (ann.type === 'initial_box') {
      const totalH = lines.length * lineHeight;
      let y = Math.max(4, (pxHeight - totalH) / 2);
      ctx.textAlign = 'center';
      lines.forEach((ln) => {
        ctx.fillText(ln, pxWidth / 2, y);
        y += lineHeight;
      });
    } else {
      let y = 5;
      lines.forEach((ln) => {
        ctx.fillText(ln, padX, y);
        y += lineHeight;
      });
    }

    return c.toDataURL('image/png');
  }

  async exportAnnotatedPdf(container) {
    if (!this.pdfBytes) return;
    const btn = container.querySelector('#pdf-ann-export-btn');
    if (btn) {
      btn.disabled = true;
      btn.innerHTML = '<i class="fa-solid fa-spinner fa-spin"></i> Đang xuất...';
    }

    try {
      await this.ensureLibs();
      const { PDFDocument } = window.PDFLIB;
      const doc = await PDFDocument.load(this.pdfBytes.slice());
      const pages = doc.getPages();

      for (const ann of this.annotations) {
        const page = pages[ann.page - 1];
        if (!page) continue;
        const { width, height } = page.getSize();
        const w = (ann.wPct / 100) * width;
        const h = (ann.hPct / 100) * height;
        const x = (ann.xPct / 100) * width;
        const y = height - (ann.yPct / 100) * height - h;

        let dataUrl = '';
        if (ann.type === 'initial_sig' && ann.sigDataUrl) {
          dataUrl = ann.sigDataUrl;
        } else {
          dataUrl = this.renderTextAnnotationToPng(ann, w, h);
        }
        if (!dataUrl) continue;

        const imgBytes = await fetch(dataUrl).then((r) => r.arrayBuffer());
        const embedded = dataUrl.startsWith('data:image/jpeg') || dataUrl.startsWith('data:image/jpg')
          ? await doc.embedJpg(imgBytes)
          : await doc.embedPng(imgBytes);
        page.drawImage(embedded, { x, y, width: w, height: h });
      }

      const outBytes = await doc.save();
      const blob = new Blob([outBytes], { type: 'application/pdf' });
      const url = URL.createObjectURL(blob);
      const a = document.createElement('a');
      const base = this.fileName.replace(/\.pdf$/i, '') || 'document';
      a.href = url;
      a.download = `${base}_noted.pdf`;
      document.body.appendChild(a);
      a.click();
      a.remove();
      setTimeout(() => URL.revokeObjectURL(url), 1500);
      this.office?.showToast?.(`Đã xuất file ${base}_noted.pdf!`, 'success');
    } catch (err) {
      console.error('Lỗi xuất PDF:', err);
      this.office?.showToast?.(`Lỗi xuất PDF: ${err.message || err}`, 'error');
    } finally {
      if (btn && document.body.contains(btn)) {
        btn.disabled = false;
        btn.innerHTML = '<i class="fa-solid fa-download"></i> Xuất file PDF';
      }
    }
  }
}
