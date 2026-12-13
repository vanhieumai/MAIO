/**
 * PDF Sticky Note Annotator
 * Mở file PDF bất kỳ, click chọn vị trí trên trang để thêm Note (nhập nội dung ngay khi thêm),
 * kéo thả điều chỉnh vị trí, nhân bản sang tất cả trang và xuất ra file PDF với PDF Note chuẩn (/Subtype /Text).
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
    this.pdfBytes = null;
    this.numPages = 0;
    this.zoom = 1.15;
    this.toolMode = 'note'; // 'note' | 'select'
    this.notes = []; // { id, page, xPct, yPct, text, openByDefault }
    this.selectedId = null;
    this.nextId = 1;
    this.pdfDoc = null;
    this._useDisableWorker = false;
  }

  async ensureLibs() {
    await loadScriptOnce(PDFJS_CDN, 'pdfjs');
    if (window.pdfjsLib && !this._workerReady && !this._useDisableWorker) {
      try {
        const res = await fetch(PDFJS_WORKER_CDN);
        if (res.ok) {
          const blob = await res.blob();
          window.pdfjsLib.GlobalWorkerOptions.workerSrc = URL.createObjectURL(blob);
          this._workerReady = true;
        } else {
          this._useDisableWorker = true;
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

  render(container) {
    if (!container) return;
    const selectedNote = this.notes.find((n) => n.id === this.selectedId) || null;

    container.innerHTML = `
      <div class="office-card" style="padding: 14px 16px;">
        <div style="display: flex; flex-wrap: wrap; justify-content: space-between; align-items: center; gap: 10px; padding-bottom: 12px; border-bottom: 1px solid var(--border-color);">
          <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 8px;">
            <label class="button button-primary button-sm" style="cursor: pointer; margin: 0;">
              <i class="fa-solid fa-file-arrow-up"></i> ${this.fileName ? 'Đổi file PDF' : 'Chọn file PDF'}
              <input type="file" id="pdf-ann-file-input" accept="application/pdf,.pdf" style="display: none;">
            </label>
            ${this.fileName ? `<span style="font-size: 0.82rem; font-weight: 700; color: var(--text-main);"><i class="fa-regular fa-file-pdf" style="color: #dc2626;"></i> ${escapeHtml(this.fileName)} (${this.numPages} trang)</span>` : `<span style="font-size: 0.8rem; color: var(--text-muted);">Click lên vị trí bất kỳ trên trang PDF để gắn Note (ký nháy, người ký, ghi chú...)</span>`}
          </div>

          <div style="display: flex; flex-wrap: wrap; align-items: center; gap: 6px;">
            <div style="display: inline-flex; border: 1px solid var(--border-color); border-radius: 7px; overflow: hidden; background: var(--bg-card);">
              <button type="button" class="button button-sm pdf-ann-mode-btn" data-mode="note" style="border: none; border-radius: 0; ${this.toolMode === 'note' ? 'background: #d97706; color: #fff;' : 'background: transparent; color: var(--text-main);'}">
                <i class="fa-solid fa-note-sticky"></i> Thêm Note
              </button>
              <button type="button" class="button button-sm pdf-ann-mode-btn" data-mode="select" style="border: none; border-left: 1px solid var(--border-color); border-radius: 0; ${this.toolMode === 'select' ? 'background: #2563eb; color: #fff;' : 'background: transparent; color: var(--text-main);'}">
                <i class="fa-solid fa-arrow-pointer"></i> Di chuyển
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

        <div style="display: grid; grid-template-columns: minmax(0, 1fr) 290px; gap: 14px; margin-top: 12px; align-items: start;">
          <div id="pdf-ann-viewer" style="background: #cbd5e1; border-radius: 8px; padding: 16px; min-height: 520px; max-height: 75vh; overflow: auto; display: flex; flex-direction: column; align-items: center; gap: 16px;">
            ${!this.pdfBytes ? `
              <div style="margin: auto; text-align: center; color: #334155; background: rgba(255,255,255,0.94); padding: 36px 28px; border-radius: 12px; max-width: 440px;">
                <i class="fa-regular fa-file-pdf" style="font-size: 2.8rem; color: #dc2626; margin-bottom: 10px;"></i>
                <div style="font-weight: 700; font-size: 1rem; margin-bottom: 6px;">Chưa có file PDF nào được mở</div>
                <div style="font-size: 0.82rem; color: #64748b; margin-bottom: 14px;">Chọn file PDF để gắn Note (ký nháy, người ký, ghi chú...) vào các vị trí trên từng trang.</div>
                <label class="button button-primary button-sm" style="cursor: pointer;">
                  <i class="fa-solid fa-folder-open"></i> Chọn file PDF từ máy
                  <input type="file" id="pdf-ann-empty-input" accept="application/pdf,.pdf" style="display: none;">
                </label>
              </div>
            ` : '<div id="pdf-ann-pages-host" style="display: flex; flex-direction: column; gap: 16px; align-items: center;"></div>'}
          </div>

          <div style="border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); padding: 12px; display: flex; flex-direction: column; gap: 10px; max-height: 75vh; overflow-y: auto;">
            <div style="font-weight: 700; font-size: 0.86rem; display: flex; justify-content: space-between; align-items: center;">
              <span><i class="fa-solid fa-note-sticky" style="color: #eab308;"></i> Danh sách Note (${this.notes.length})</span>
              ${this.notes.length > 0 ? `<button type="button" id="pdf-ann-clear-all" class="button button-outline button-sm" style="padding: 2px 7px; font-size: 0.72rem; color: #dc2626; border-color: #fecaca;">Xóa hết</button>` : ''}
            </div>

            ${selectedNote ? `
              <div style="padding: 10px; border-radius: 7px; border: 1px solid #fde047; background: #fefce8; display: flex; flex-direction: column; gap: 8px; font-size: 0.8rem;">
                <div style="font-weight: 700; color: #854d0e; display: flex; justify-content: space-between; align-items: center;">
                  <span>Note (Trang ${selectedNote.page})</span>
                  <button type="button" id="pdf-ann-del-selected" style="border: none; background: transparent; color: #dc2626; cursor: pointer;" title="Xóa Note này"><i class="fa-solid fa-trash-can"></i></button>
                </div>
                <div>
                  <label style="display: block; font-size: 0.74rem; font-weight: 600; color: #713f12; margin-bottom: 3px;">Nội dung Note:</label>
                  <textarea id="pdf-ann-edit-text" rows="3" style="width: 100%; padding: 6px 8px; border: 1px solid #eab308; border-radius: 5px; font-size: 0.82rem; background: #fff;">${escapeHtml(selectedNote.text || '')}</textarea>
                </div>
                <label style="display: flex; align-items: center; gap: 6px; font-size: 0.76rem; color: #713f12; cursor: pointer;">
                  <input type="checkbox" id="pdf-ann-edit-open" ${selectedNote.openByDefault ? 'checked' : ''}>
                  <span>Mở sẵn hộp nội dung khi mở PDF</span>
                </label>
                ${this.numPages > 1 ? `
                  <button type="button" id="pdf-ann-clone-all-pages" class="button button-outline button-sm" style="width: 100%; background: #fff; color: #854d0e; border-color: #fde047;">
                    <i class="fa-solid fa-clone"></i> Nhân bản Note sang tất cả ${this.numPages} trang
                  </button>
                ` : ''}
              </div>
            ` : `
              <div style="font-size: 0.78rem; color: var(--text-muted); padding: 10px; background: var(--bg-card-subtle); border-radius: 6px;">
                ${this.toolMode === 'note' ? '💡 Click lên trang PDF để đặt icon Note mới và nhập nội dung.' : 'Chọn một Note trên trang PDF (hoặc bấm vào danh sách bên dưới) để sửa nội dung hoặc kéo thả vị trí.'}
              </div>
            `}

            <div style="display: flex; flex-direction: column; gap: 6px;">
              ${this.notes.map((n, idx) => {
                const isSel = n.id === this.selectedId;
                return `
                  <div class="pdf-ann-list-item" data-ann-id="${n.id}" style="padding: 7px 9px; border-radius: 6px; border: 1.5px solid ${isSel ? '#eab308' : 'var(--border-color)'}; background: ${isSel ? '#fefce8' : 'var(--bg-card-subtle)'}; cursor: pointer; font-size: 0.78rem;">
                    <div style="display: flex; justify-content: space-between; align-items: center; font-weight: 700;">
                      <span><i class="fa-solid fa-note-sticky" style="color: #eab308;"></i> #${idx + 1} — Trang ${n.page}</span>
                      <button type="button" class="pdf-ann-del-item" data-del-id="${n.id}" style="border: none; background: transparent; color: #dc2626; cursor: pointer; padding: 0 3px;" title="Xóa"><i class="fa-solid fa-xmark"></i></button>
                    </div>
                    <div style="color: var(--text-muted); margin-top: 2px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis;">${escapeHtml(n.text || '(Trống)')}</div>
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

  bindEvents(container) {
    const handleFileChange = async (e) => {
      const input = e.target;
      const file = input.files?.[0];
      if (!file) return;
      try {
        await this.ensureLibs();
        const buf = await file.arrayBuffer();
        this.pdfBytes = new Uint8Array(buf);
        this.fileName = file.name;
        this.notes = [];
        this.selectedId = null;
        try {
          this.pdfDoc = await window.pdfjsLib.getDocument({
            data: this.pdfBytes.slice(),
            disableWorker: Boolean(this._useDisableWorker),
          }).promise;
        } catch (_) {
          this._useDisableWorker = true;
          this.pdfDoc = await window.pdfjsLib.getDocument({
            data: this.pdfBytes.slice(),
            disableWorker: true,
          }).promise;
        }
        this.numPages = this.pdfDoc.numPages;
        this.render(container);
      } catch (err) {
        console.error('Lỗi mở file PDF:', err);
        this.office?.showToast?.(`Không mở được file PDF: ${err.message || err}`, 'error');
      } finally {
        input.value = '';
      }
    };

    container.querySelector('#pdf-ann-file-input')?.addEventListener('change', handleFileChange);
    container.querySelector('#pdf-ann-empty-input')?.addEventListener('change', handleFileChange);

    container.querySelectorAll('.pdf-ann-mode-btn').forEach((btn) => {
      btn.addEventListener('click', () => {
        this.toolMode = btn.getAttribute('data-mode') || 'note';
        this.render(container);
      });
    });

    container.querySelector('#pdf-ann-zoom')?.addEventListener('change', (e) => {
      this.zoom = Number(e.target.value) || 1.15;
      this.render(container);
    });

    container.querySelector('#pdf-ann-clear-all')?.addEventListener('click', () => {
      this.notes = [];
      this.selectedId = null;
      this.render(container);
    });

    container.querySelector('#pdf-ann-del-selected')?.addEventListener('click', () => {
      this.notes = this.notes.filter((n) => n.id !== this.selectedId);
      this.selectedId = null;
      this.render(container);
    });

    container.querySelectorAll('.pdf-ann-del-item').forEach((btn) => {
      btn.addEventListener('click', (e) => {
        e.stopPropagation();
        const id = Number(btn.getAttribute('data-del-id'));
        this.notes = this.notes.filter((n) => n.id !== id);
        if (this.selectedId === id) this.selectedId = null;
        this.render(container);
      });
    });

    container.querySelectorAll('.pdf-ann-list-item').forEach((el) => {
      el.addEventListener('click', () => {
        const id = Number(el.getAttribute('data-ann-id'));
        this.selectedId = id;
        const n = this.notes.find((x) => x.id === id);
        this.render(container);
        if (n) {
          setTimeout(() => {
            container.querySelector(`[data-pdf-page="${n.page}"]`)?.scrollIntoView({ behavior: 'smooth', block: 'center' });
          }, 50);
        }
      });
    });

    container.querySelector('#pdf-ann-edit-text')?.addEventListener('input', (e) => {
      const n = this.notes.find((x) => x.id === this.selectedId);
      if (!n) return;
      n.text = e.target.value;
      const listTxt = container.querySelector(`.pdf-ann-list-item[data-ann-id="${n.id}"] div:last-child`);
      if (listTxt) listTxt.textContent = n.text || '(Trống)';
      const pinEl = container.querySelector(`.pdf-ann-note-pin[data-ann-id="${n.id}"]`);
      if (pinEl) pinEl.title = n.text || 'Note';
    });

    container.querySelector('#pdf-ann-edit-open')?.addEventListener('change', (e) => {
      const n = this.notes.find((x) => x.id === this.selectedId);
      if (n) n.openByDefault = Boolean(e.target.checked);
    });

    container.querySelector('#pdf-ann-clone-all-pages')?.addEventListener('click', () => {
      const src = this.notes.find((x) => x.id === this.selectedId);
      if (!src) return;
      let added = 0;
      for (let p = 1; p <= this.numPages; p += 1) {
        if (p === src.page) continue;
        this.notes.push({ ...src, id: this.nextId++, page: p });
        added += 1;
      }
      this.office?.showToast?.(`Đã nhân bản Note sang ${added} trang còn lại!`, 'success');
      this.render(container);
    });

    container.querySelector('#pdf-ann-export-btn')?.addEventListener('click', () => {
      this.exportAnnotatedPdf(container);
    });
  }

  openNoteInputModal(pageNum, xPct, yPct, container) {
    document.getElementById('pdf-note-input-modal')?.remove();
    const modal = document.createElement('div');
    modal.id = 'pdf-note-input-modal';
    modal.className = 'modal-overlay';
    modal.style.zIndex = '11600';
    modal.innerHTML = `
      <div style="background: #fff; color: #0f172a; border-radius: 12px; width: 92%; max-width: 400px; border: 1px solid #e2e8f0; box-shadow: 0 20px 44px rgba(15,23,42,0.28); overflow: hidden;">
        <div style="padding: 12px 16px; background: #fefce8; border-bottom: 1px solid #fde047; display: flex; justify-content: space-between; align-items: center;">
          <strong style="font-size: 0.94rem; color: #854d0e;"><i class="fa-solid fa-note-sticky" style="color: #eab308;"></i> Nhập nội dung Note (Trang ${pageNum})</strong>
          <button type="button" id="pdf-note-modal-close" style="border: none; background: transparent; cursor: pointer; font-size: 1rem; color: #713f12;"><i class="fa-solid fa-xmark"></i></button>
        </div>
        <div style="padding: 14px 16px; display: flex; flex-direction: column; gap: 10px;">
          <textarea id="pdf-note-modal-text" rows="3" placeholder="Ví dụ: 1, 2, Ký nháy, Vị trí ký..." style="width: 100%; padding: 8px 10px; border: 1.5px solid #eab308; border-radius: 6px; font-size: 0.88rem;"></textarea>
          <label style="display: flex; align-items: center; gap: 6px; font-size: 0.8rem; color: #475569; cursor: pointer;">
            <input type="checkbox" id="pdf-note-modal-open">
            <span>Mở sẵn hộp nội dung khi xem trong Foxit / Acrobat</span>
          </label>
        </div>
        <div style="padding: 10px 16px; background: #f8fafc; border-top: 1px solid #e2e8f0; display: flex; justify-content: flex-end; gap: 8px;">
          <button type="button" id="pdf-note-modal-cancel" class="button button-outline button-sm">Hủy</button>
          <button type="button" id="pdf-note-modal-save" class="button button-primary button-sm" style="background: #d97706; border-color: #d97706;">Thêm Note</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);

    const ta = modal.querySelector('#pdf-note-modal-text');
    setTimeout(() => ta?.focus(), 30);

    const close = () => modal.remove();
    const save = () => {
      const text = (ta?.value || '').trim() || 'Note';
      const openByDefault = Boolean(modal.querySelector('#pdf-note-modal-open')?.checked);
      const note = {
        id: this.nextId++,
        page: pageNum,
        xPct,
        yPct,
        text,
        openByDefault,
      };
      this.notes.push(note);
      this.selectedId = note.id;
      close();
      this.render(container);
    };

    modal.querySelector('#pdf-note-modal-close')?.addEventListener('click', close);
    modal.querySelector('#pdf-note-modal-cancel')?.addEventListener('click', close);
    modal.querySelector('#pdf-note-modal-save')?.addEventListener('click', save);
    modal.addEventListener('click', (e) => { if (e.target === modal) close(); });
    ta?.addEventListener('keydown', (e) => {
      if (e.key === 'Enter' && (e.ctrlKey || !e.shiftKey)) {
        e.preventDefault();
        save();
      }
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
      wrap.style.cssText = `position: relative; width: ${vp.width}px; height: ${vp.height}px; background: #fff; box-shadow: 0 4px 16px rgba(15,23,42,0.2); user-select: none; cursor: ${this.toolMode === 'note' ? 'crosshair' : 'default'};`;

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

      wrap.addEventListener('click', (e) => {
        if (this.toolMode !== 'note') return;
        if (e.target.closest('.pdf-ann-note-pin')) return;
        const rect = wrap.getBoundingClientRect();
        const xPct = Math.max(0, Math.min(96, ((e.clientX - rect.left) / rect.width) * 100));
        const yPct = Math.max(0, Math.min(96, ((e.clientY - rect.top) / rect.height) * 100));
        this.openNoteInputModal(p, xPct, yPct, container);
      });

      this.renderPageNotes(wrap, p, container);
      host.appendChild(wrap);
    }
  }

  renderPageNotes(wrap, pageNum, container) {
    this.notes.filter((n) => n.page === pageNum).forEach((note) => {
      const isSel = note.id === this.selectedId;
      const pin = document.createElement('div');
      pin.className = 'pdf-ann-note-pin';
      pin.setAttribute('data-ann-id', String(note.id));
      pin.title = note.text || 'Note';
      pin.style.cssText = `
        position: absolute;
        left: ${note.xPct}%;
        top: ${note.yPct}%;
        width: 24px;
        height: 22px;
        transform: translate(-20%, -20%);
        background: #fef08a;
        border: ${isSel ? '2px solid #2563eb' : '1.5px solid #ca8a04'};
        border-radius: 4px;
        box-shadow: 0 2px 6px rgba(0,0,0,0.22);
        display: flex;
        align-items: center;
        justify-content: center;
        cursor: move;
        z-index: ${isSel ? '20' : '10'};
      `;
      pin.innerHTML = `<i class="fa-solid fa-note-sticky" style="color: #ca8a04; font-size: 13px; pointer-events: none;"></i>`;

      pin.addEventListener('mousedown', (e) => {
        e.stopPropagation();
        this.selectedId = note.id;
        const wrapRect = wrap.getBoundingClientRect();
        const startX = e.clientX;
        const startY = e.clientY;
        const origX = note.xPct;
        const origY = note.yPct;

        const onMove = (ev) => {
          const dx = ((ev.clientX - startX) / wrapRect.width) * 100;
          const dy = ((ev.clientY - startY) / wrapRect.height) * 100;
          note.xPct = Math.max(0, Math.min(97, origX + dx));
          note.yPct = Math.max(0, Math.min(97, origY + dy));
          pin.style.left = `${note.xPct}%`;
          pin.style.top = `${note.yPct}%`;
        };

        const onUp = () => {
          window.removeEventListener('mousemove', onMove);
          window.removeEventListener('mouseup', onUp);
          this.render(container);
        };

        window.addEventListener('mousemove', onMove);
        window.addEventListener('mouseup', onUp);
      });

      wrap.appendChild(pin);
    });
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
      const { PDFDocument, PDFName, PDFArray, PDFHexString } = window.PDFLIB;
      const doc = await PDFDocument.load(this.pdfBytes.slice());
      const pages = doc.getPages();

      for (const note of this.notes) {
        const page = pages[note.page - 1];
        if (!page) continue;
        const { width, height } = page.getSize();
        const x = Math.max(8, Math.min(width - 26, (note.xPct / 100) * width));
        const y = Math.max(10, Math.min(height - 26, height - (note.yPct / 100) * height - 18));

        let annots = page.node.lookupMaybe(PDFName.of('Annots'), PDFArray);
        if (!annots) {
          annots = doc.context.obj([]);
          page.node.set(PDFName.of('Annots'), annots);
        }

        const annotRef = doc.context.register(
          doc.context.obj({
            Type: 'Annot',
            Subtype: 'Text',
            Rect: [x, y, x + 20, y + 20],
            Contents: PDFHexString.fromText(String(note.text || '')),
            T: PDFHexString.fromText('MAIO'),
            Name: 'Note',
            C: [1, 1, 0],
            Open: Boolean(note.openByDefault),
          })
        );
        annots.push(annotRef);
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
      this.office?.showToast?.(`Đã xuất file ${base}_noted.pdf với ${this.notes.length} Note!`, 'success');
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
