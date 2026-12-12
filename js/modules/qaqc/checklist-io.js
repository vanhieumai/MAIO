/**
 * MAIO QA/QC — Checklist Parser, Image Compressor & Exporter (Word / Excel / PDF)
 */

function escapeHtml(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

export function compressEvidenceImage(file, maxW = 900, maxH = 700, quality = 0.78) {
  return new Promise((resolve, reject) => {
    if (!file) return reject(new Error('Chưa chọn tệp ảnh'));
    const reader = new FileReader();
    reader.onload = () => {
      const img = new Image();
      img.onload = () => {
        let w = img.width || maxW;
        let h = img.height || maxH;
        const ratio = Math.min(maxW / w, maxH / h, 1);
        w = Math.max(1, Math.round(w * ratio));
        h = Math.max(1, Math.round(h * ratio));
        const canvas = document.createElement('canvas');
        canvas.width = w;
        canvas.height = h;
        const ctx = canvas.getContext('2d');
        ctx.fillStyle = '#ffffff';
        ctx.fillRect(0, 0, w, h);
        ctx.drawImage(img, 0, 0, w, h);
        resolve(canvas.toDataURL('image/jpeg', quality));
      };
      img.onerror = () => reject(new Error('Không thể đọc tệp ảnh'));
      img.src = reader.result;
    };
    reader.onerror = () => reject(new Error('Lỗi đọc file ảnh'));
    reader.readAsDataURL(file);
  });
}

function cleanCellText(text) {
  return String(text ?? '')
    .replace(/<td[^>]*\/?>/gi, '')
    .replace(/<\/td>/gi, '')
    .replace(/\u00a0/g, ' ')
    .trim();
}

function parseVnDateToIso(text) {
  const m = String(text || '').match(/(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (!m) return '';
  const dd = m[1].padStart(2, '0');
  const mm = m[2].padStart(2, '0');
  const yyyy = m[3];
  return `${yyyy}-${mm}-${dd}`;
}

function formatIsoToVn(iso) {
  if (!iso) return '....../....../2026';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return String(iso);
  return `${m[3]}/${m[2]}/${m[1]}`;
}

function normalizeEvalStatus(val) {
  const s = String(val || '').trim().toUpperCase();
  if (s === 'P' || s === 'ĐẠT') return 'P';
  if (s === 'NC' || s === 'KHÔNG ĐẠT') return 'NC';
  if (s === 'N') return 'N';
  if (s === 'NA' || s === 'N/A') return 'NA';
  return 'NC';
}

export function parseChecklistRows(rawRows) {
  const rows = (rawRows || [])
    .map((r) => (Array.isArray(r) ? r.map(cleanCellText) : [cleanCellText(r)]))
    .filter((r) => r.some((c) => c !== ''));

  const result = {
    title: 'BIÊN BẢN KIỂM TRA (CHECKLIST)',
    inspectionDate: '',
    workItem: '',
    location: '',
    reportNo: '',
    drawings: '',
    attachments: '',
    basis: '',
    conclusion: '',
    sections: [],
  };

  let inTableBody = false;
  let currentSection = null;
  let expectingReportNoNextRow = false;

  const ensureSection = (secTitle = 'I. Danh mục kiểm tra') => {
    if (!currentSection) {
      currentSection = {
        id: `SEC-${Date.now()}-${result.sections.length + 1}`,
        title: secTitle,
        items: [],
      };
      result.sections.push(currentSection);
    }
    return currentSection;
  };

  for (let i = 0; i < rows.length; i++) {
    const row = rows[i];
    const nonEmpty = row.filter((c) => c !== '');
    if (nonEmpty.length === 0) continue;

    const first = row[0] || '';
    const joined = nonEmpty.join(' ');
    const joinedLower = joined.toLowerCase();

    // Bỏ qua dòng phân cách markdown |---|---|
    if (nonEmpty.every((c) => /^:?-{2,}:?$/.test(c))) continue;

    // Bỏ qua dòng placeholder ảnh hiện trường
    if (/^hình ảnh hiện trường minh họa/i.test(first) || /^hình ảnh hiện trường minh họa/i.test(joined)) {
      continue;
    }

    // Dòng header bảng nghiệm thu: STT | Các mục nghiệm thu | Ý kiến | TVGS | TT | NTC
    if (
      first.toUpperCase() === 'STT' &&
      joinedLower.includes('mục nghiệm thu')
    ) {
      inTableBody = true;
      continue;
    }

    if (!inTableBody) {
      // Trích xuất thông tin header trước bảng
      if (joinedLower.includes('biên bản kiểm tra') || joinedLower.includes('checklist')) {
        const titleCell = row.find((c) => /biên bản kiểm tra|checklist/i.test(c)) || joined;
        result.title = titleCell.replace(/\[LOGO[^\]]*\]/gi, '').trim();
      }
      const dateCell = row.find((c) => /ngày kiểm tra/i.test(c));
      if (dateCell) {
        const parsedDate = parseVnDateToIso(dateCell);
        if (parsedDate) result.inspectionDate = parsedDate;
      }
      if (/^hạng mục công việc/i.test(first)) {
        result.workItem = row[1] || '';
        const sbIdx = row.findIndex((c) => /^số biên bản/i.test(c));
        if (sbIdx >= 0) {
          if (row[sbIdx + 1]) result.reportNo = row[sbIdx + 1];
          else expectingReportNoNextRow = true;
        }
        continue;
      }
      if (/^vị trí/i.test(first)) {
        result.location = row[1] || '';
        if (expectingReportNoNextRow && row[2]) {
          result.reportNo = row[2];
          expectingReportNoNextRow = false;
        }
        continue;
      }
      if (/^theo các bản vẽ/i.test(first)) {
        result.drawings = row[1] || '';
        continue;
      }
      if (/^đính kèm/i.test(first)) {
        result.attachments = row[1] || '';
        continue;
      }
      if (/^căn cứ/i.test(first)) {
        result.basis = row[1] || '';
        continue;
      }
      continue;
    }

    // Trong phần thân bảng nghiệm thu
    if (/^ghi chú:/i.test(first) || /^ghi chú:/i.test(joined)) {
      continue;
    }
    if (/^ý kiến nhận xét|kết luận nghiệm thu/i.test(first) || /^ý kiến nhận xét\s*\/\s*kết luận/i.test(joined)) {
      result.conclusion = joined
        .replace(/^ý kiến nhận xét\s*\/\s*kết luận nghiệm thu\s*:?\s*/i, '')
        .trim();
      continue;
    }
    // Bỏ qua dòng chữ ký cuối bảng
    if (
      (joinedLower.includes('tvgs') && joinedLower.includes('tổng thầu') && joinedLower.includes('nhà thầu')) ||
      joinedLower.includes('(ký, ghi rõ họ tên)')
    ) {
      continue;
    }

    // Dòng mục nghiệm thu: cột 0 là số STT
    if (/^\d+$/.test(first)) {
      const sec = ensureSection();
      sec.items.push({
        id: `ITEM-${Date.now()}-${sec.items.length + 1}-${Math.random().toString(36).slice(2, 5)}`,
        stt: first,
        content: row[1] || '',
        opinion: row[2] || '',
        tvgsStatus: normalizeEvalStatus(row[3]),
        ttStatus: normalizeEvalStatus(row[4]),
        ntcStatus: normalizeEvalStatus(row[5]),
        images: [],
      });
      continue;
    }

    // Dòng tiêu đề khu vực (vd: I. P. MASTER (10 lỗi))
    if (nonEmpty.length === 1 || /^[IVXLC]+\.\s+/i.test(first)) {
      const cleanSecTitle = first
        .replace(/\(\s*\d+\s*lỗi\s*\)/i, '')
        .trim();
      currentSection = {
        id: `SEC-${Date.now()}-${result.sections.length + 1}`,
        title: cleanSecTitle || first,
        items: [],
      };
      result.sections.push(currentSection);
    }
  }

  return result;
}

export function parseChecklistTextOrHtml(rawText) {
  const txt = String(rawText || '').trim();
  if (!txt) return parseChecklistRows([]);

  // Trường hợp HTML table
  if (/<tr[\s>]/i.test(txt)) {
    const parser = new DOMParser();
    const doc = parser.parseFromString(`<table>${txt}</table>`, 'text/html');
    const rows = Array.from(doc.querySelectorAll('tr')).map((tr) =>
      Array.from(tr.querySelectorAll('th,td')).map((td) => td.textContent || '')
    );
    return parseChecklistRows(rows);
  }

  const lines = txt.split(/\r?\n/);
  const rows = lines.map((line) => {
    const trimmed = line.trim();
    if (!trimmed) return [];
    if (trimmed.includes('|')) {
      let parts = trimmed.split('|').map((p) => p.trim());
      if (parts[0] === '') parts = parts.slice(1);
      if (parts.length > 0 && parts[parts.length - 1] === '') parts = parts.slice(0, -1);
      return parts;
    }
    return trimmed.split('\t').map((p) => p.trim());
  });

  return parseChecklistRows(rows);
}

export async function parseChecklistExcelFile(file) {
  if (!window.XLSX) {
    throw new Error('Chưa nạp thư viện XLSX để đọc file Excel.');
  }
  const buf = await file.arrayBuffer();
  const wb = window.XLSX.read(buf, { type: 'array' });
  const firstSheet = wb.SheetNames?.[0];
  if (!firstSheet) throw new Error('File Excel không có sheet nào.');
  const ws = wb.Sheets[firstSheet];
  const rows = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
  return parseChecklistRows(rows);
}

export function buildChecklistDocumentHtml(checklist, projectSettings = {}, { forWord = false } = {}) {
  const prjName = (projectSettings.projectName || 'DỰ ÁN CHƯA CÀI ĐẶT').toUpperCase();
  const prjLoc = projectSettings.location || '';

  const leftLogo = checklist.tvgsLogo || projectSettings.tvgsLogo || projectSettings.investorLogo || '';
  const rightLogo = checklist.contractorLogo || checklist.generalContractorLogo || projectSettings.generalContractorLogo || '';
  const subLeftLogo = checklist.generalContractorLogo || projectSettings.generalContractorLogo || leftLogo;

  const logoImgHtml = (src, fallbackText) =>
    src
      ? `<img src="${src}" style="max-height:46px; max-width:110px; object-fit:contain;" />`
      : `<span style="font-size:10px; color:#64748b; font-weight:700;">${escapeHtml(fallbackText)}</span>`;

  const sections = Array.isArray(checklist.sections) ? checklist.sections : [];
  let runningStt = 0;

  const bodyRowsHtml = sections.map((sec) => {
    const items = Array.isArray(sec.items) ? sec.items : [];
    const secHeader = `
      <tr>
        <td colspan="6" style="background:#e2e8f0; font-weight:700; padding:6px 8px; text-align:left; font-size:12px;">
          ${escapeHtml(sec.title)} (${items.length} mục)
        </td>
      </tr>
    `;
    const itemsHtml = items.map((it) => {
      runningStt += 1;
      const stt = it.stt || String(runningStt);
      const imgs = Array.isArray(it.images) ? it.images.filter(Boolean) : [];
      const imgRowsHtml = imgs.length === 0 ? '' : (() => {
        const pairs = [];
        for (let i = 0; i < imgs.length; i += 2) {
          pairs.push(imgs.slice(i, i + 2));
        }
        return `
          <tr>
            <td colspan="6" style="padding:6px 8px; background:#fafafa;">
              <div style="font-size:11px; font-style:italic; color:#475569; margin-bottom:5px;">
                Hình ảnh hiện trường minh họa - Mục #${escapeHtml(stt)}:
              </div>
              ${pairs.map((pair) => `
                <table style="width:100%; border-collapse:collapse; margin-bottom:4px;">
                  <tr>
                    ${pair.map((imgSrc) => `
                      <td style="width:${pair.length === 2 ? '50%' : '100%'}; border:none; padding:4px; text-align:center; vertical-align:middle;">
                        <img src="${imgSrc}" style="max-width:100%; width:${pair.length === 2 ? '300px' : '420px'}; max-height:220px; object-fit:contain; border:1px solid #cbd5e1;" />
                      </td>
                    `).join('')}
                  </tr>
                </table>
              `).join('')}
            </td>
          </tr>
        `;
      })();

      return `
        <tr>
          <td style="text-align:center; font-weight:600; padding:5px 6px;">${escapeHtml(stt)}</td>
          <td style="padding:5px 8px;">${escapeHtml(it.content)}</td>
          <td style="padding:5px 8px;">${escapeHtml(it.opinion)}</td>
          <td style="text-align:center; font-weight:700; padding:5px 4px;">${escapeHtml(it.tvgsStatus)}</td>
          <td style="text-align:center; font-weight:700; padding:5px 4px;">${escapeHtml(it.ttStatus)}</td>
          <td style="text-align:center; font-weight:700; padding:5px 4px;">${escapeHtml(it.ntcStatus)}</td>
        </tr>
        ${imgRowsHtml}
      `;
    }).join('');
    return secHeader + itemsHtml;
  }).join('');

  const tvgsName = checklist.tvgsUnitName || projectSettings.supervisionConsultant || projectSettings.investor || 'Tư vấn giám sát';
  const ttName = checklist.generalContractorUnitName || projectSettings.generalContractor || 'Tổng thầu';
  const ntcName = checklist.contractorUnitName || 'Nhà thầu';

  const formatSignerBlock = (unitName, signerName, signerTitle) => `
    <div style="font-weight:700; font-size:12px; margin-bottom:4px;">${escapeHtml(unitName)}</div>
    <div style="font-style:italic; font-size:11px; color:#475569; margin-bottom:48px;">(Ký, ghi rõ họ tên)</div>
    <div style="font-weight:700; font-size:12px;">${escapeHtml(signerName || '')}</div>
    ${signerTitle ? `<div style="font-size:11px; color:#334155;">${escapeHtml(signerTitle)}</div>` : ''}
  `;

  return `
    <!DOCTYPE html>
    <html ${forWord ? 'xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word" xmlns="http://www.w3.org/TR/REC-html40"' : ''}>
    <head>
      <meta charset="utf-8">
      <title>${escapeHtml(checklist.title || 'Biên bản kiểm tra')}</title>
      <style>
        @page { size: A4 portrait; margin: 14mm 12mm; }
        body { font-family: "Times New Roman", Times, serif; font-size: 12px; color: #0f172a; margin: 0; padding: ${forWord ? '0' : '12px'}; }
        table.main-tbl { width: 100%; border-collapse: collapse; table-layout: fixed; }
        table.main-tbl th, table.main-tbl td { border: 1px solid #334155; vertical-align: middle; word-wrap: break-word; }
      </style>
    </head>
    <body>
      <table class="main-tbl">
        <colgroup>
          <col style="width:42px;">
          <col style="width:48%;">
          <col style="width:20%;">
          <col style="width:52px;">
          <col style="width:52px;">
          <col style="width:52px;">
        </colgroup>
        <tr>
          <td colspan="2" style="text-align:center; padding:6px;">
            <div style="display:flex; align-items:center; justify-content:space-between; gap:8px;">
              <div style="width:110px; text-align:center;">${logoImgHtml(leftLogo, 'LOGO CĐT / TVGS')}</div>
              <div style="flex:1; text-align:center;">
                <div style="font-weight:700; font-size:13px;">${escapeHtml(prjName)}</div>
                ${prjLoc ? `<div style="font-size:11px;">${escapeHtml(prjLoc)}</div>` : ''}
              </div>
            </div>
          </td>
          <td colspan="4" style="text-align:center; padding:6px;">
            ${logoImgHtml(rightLogo, 'LOGO NHÀ THẦU')}
          </td>
        </tr>
        <tr>
          <td style="text-align:center; padding:6px;" colspan="1">
            ${logoImgHtml(subLeftLogo, 'LOGO')}
          </td>
          <td colspan="2" style="text-align:center; padding:8px; font-weight:700; font-size:14px;">
            ${escapeHtml(checklist.title || 'BIÊN BẢN KIỂM TRA (CHECKLIST)')}
          </td>
          <td colspan="3" style="text-align:center; padding:6px; font-size:11px;">
            Ngày kiểm tra:<br><strong>${escapeHtml(formatIsoToVn(checklist.inspectionDate))}</strong>
          </td>
        </tr>
        <tr>
          <td colspan="2" style="padding:5px 8px;"><strong>Hạng mục công việc:</strong> ${escapeHtml(checklist.workItem)}</td>
          <td colspan="4" style="padding:5px 8px;"><strong>Số biên bản:</strong> ${escapeHtml(checklist.reportNo)}</td>
        </tr>
        <tr>
          <td colspan="6" style="padding:5px 8px;"><strong>Vị trí:</strong> ${escapeHtml(checklist.location)}</td>
        </tr>
        <tr>
          <td colspan="6" style="padding:5px 8px;"><strong>Theo các bản vẽ:</strong> ${escapeHtml(checklist.drawings)}</td>
        </tr>
        <tr>
          <td colspan="6" style="padding:5px 8px;"><strong>Đính kèm:</strong> ${escapeHtml(checklist.attachments)}</td>
        </tr>
        <tr>
          <td colspan="6" style="padding:5px 8px;"><strong>Căn cứ:</strong> ${escapeHtml(checklist.basis)}</td>
        </tr>
        <tr style="background:#f1f5f9; font-weight:700; text-align:center;">
          <th style="padding:6px;">STT</th>
          <th style="padding:6px;">Các mục nghiệm thu</th>
          <th style="padding:6px;">Ý kiến</th>
          <th style="padding:6px;">TVGS</th>
          <th style="padding:6px;">TT</th>
          <th style="padding:6px;">NTC</th>
        </tr>
        ${bodyRowsHtml}
        <tr>
          <td colspan="6" style="padding:6px 8px; font-size:11px;">
            <strong>Ghi chú:</strong> P: Đạt yêu cầu; &nbsp;&nbsp; NC: Không đạt yêu cầu; &nbsp;&nbsp; N: Không kiểm tra; &nbsp;&nbsp; NA: Không áp dụng
          </td>
        </tr>
        <tr>
          <td colspan="6" style="padding:8px; white-space:pre-line;">
            <strong>Ý kiến nhận xét / Kết luận nghiệm thu:</strong><br>${escapeHtml(checklist.conclusion || '')}
          </td>
        </tr>
        <tr>
          <td colspan="2" style="text-align:center; padding:10px 8px; vertical-align:top;">
            ${formatSignerBlock(tvgsName, checklist.tvgsSignerName, checklist.tvgsSignerTitle)}
          </td>
          <td colspan="2" style="text-align:center; padding:10px 8px; vertical-align:top;">
            ${formatSignerBlock(ttName, checklist.generalContractorSignerName, checklist.generalContractorSignerTitle)}
          </td>
          <td colspan="2" style="text-align:center; padding:10px 8px; vertical-align:top;">
            ${formatSignerBlock(ntcName, checklist.contractorSignerName, checklist.contractorSignerTitle)}
          </td>
        </tr>
      </table>
    </body>
    </html>
  `;
}

export function exportChecklistToWord(checklist, projectSettings) {
  const html = buildChecklistDocumentHtml(checklist, projectSettings, { forWord: true });
  const blob = new Blob(['\ufeff', html], { type: 'application/msword;charset=utf-8' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeNo = String(checklist.reportNo || checklist.title || 'Checklist').replace(/[\/\\?%*:|"<>]/g, '_').slice(0, 60);
  a.href = url;
  a.download = `${safeNo}.doc`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}

export function exportChecklistToPdf(checklist, projectSettings) {
  const html = buildChecklistDocumentHtml(checklist, projectSettings, { forWord: false });
  const win = window.open('', '_blank', 'width=980,height=780');
  if (!win) {
    throw new Error('Trình duyệt đang chặn popup. Vui lòng cho phép mở cửa sổ in để xuất PDF.');
  }
  win.document.open();
  win.document.write(html);
  win.document.close();
  win.focus();
  setTimeout(() => {
    win.print();
  }, 500);
}

export async function exportChecklistToExcel(checklist, projectSettings = {}) {
  if (!window.ExcelJS) {
    throw new Error('Chưa nạp thư viện ExcelJS để xuất file Excel.');
  }
  const wb = new window.ExcelJS.Workbook();
  const ws = wb.addWorksheet('Checklist', {
    pageSetup: { paperSize: 9, orientation: 'portrait', fitToPage: true, fitToWidth: 1, fitToHeight: 0 },
  });

  ws.columns = [
    { width: 7 },
    { width: 52 },
    { width: 22 },
    { width: 9 },
    { width: 9 },
    { width: 9 },
  ];

  const borderThin = {
    top: { style: 'thin', color: { argb: 'FF334155' } },
    left: { style: 'thin', color: { argb: 'FF334155' } },
    bottom: { style: 'thin', color: { argb: 'FF334155' } },
    right: { style: 'thin', color: { argb: 'FF334155' } },
  };
  const applyRowBorder = (row) => {
    for (let c = 1; c <= 6; c++) {
      row.getCell(c).border = borderThin;
      row.getCell(c).font = row.getCell(c).font || { name: 'Times New Roman', size: 11 };
    }
  };

  const prjName = (projectSettings.projectName || 'DỰ ÁN').toUpperCase();
  const prjLoc = projectSettings.location || '';

  const r1 = ws.addRow(['', `${prjName}\n${prjLoc}`, '', '', '', '']);
  r1.height = 46;
  ws.mergeCells(1, 2, 1, 5);
  r1.getCell(2).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  r1.getCell(2).font = { name: 'Times New Roman', size: 11, bold: true };
  applyRowBorder(r1);

  const leftLogo = checklist.tvgsLogo || projectSettings.tvgsLogo || projectSettings.investorLogo || '';
  const rightLogo = checklist.contractorLogo || checklist.generalContractorLogo || projectSettings.generalContractorLogo || '';
  if (leftLogo && leftLogo.startsWith('data:image/')) {
    const imgId = wb.addImage({ base64: leftLogo, extension: 'png' });
    ws.addImage(imgId, { tl: { col: 0.1, row: 0.1 }, ext: { width: 70, height: 38 } });
  }
  if (rightLogo && rightLogo.startsWith('data:image/')) {
    const imgId = wb.addImage({ base64: rightLogo, extension: 'png' });
    ws.addImage(imgId, { tl: { col: 5.05, row: 0.1 }, ext: { width: 70, height: 38 } });
  }

  const r2 = ws.addRow(['', checklist.title || 'BIÊN BẢN KIỂM TRA (CHECKLIST)', '', `Ngày KT:\n${formatIsoToVn(checklist.inspectionDate)}`, '', '']);
  r2.height = 38;
  ws.mergeCells(2, 2, 2, 3);
  ws.mergeCells(2, 4, 2, 6);
  r2.getCell(2).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  r2.getCell(2).font = { name: 'Times New Roman', size: 12, bold: true };
  r2.getCell(4).alignment = { horizontal: 'center', vertical: 'middle', wrapText: true };
  applyRowBorder(r2);

  const metaRows = [
    [`Hạng mục công việc: ${checklist.workItem || ''}`, `Số biên bản: ${checklist.reportNo || ''}`],
    [`Vị trí: ${checklist.location || ''}`, null],
    [`Theo các bản vẽ: ${checklist.drawings || ''}`, null],
    [`Đính kèm: ${checklist.attachments || ''}`, null],
    [`Căn cứ: ${checklist.basis || ''}`, null],
  ];
  metaRows.forEach(([leftText, rightText]) => {
    const r = ws.addRow([leftText, '', '', rightText || '', '', '']);
    const rn = r.number;
    if (rightText !== null) {
      ws.mergeCells(rn, 1, rn, 3);
      ws.mergeCells(rn, 4, rn, 6);
    } else {
      ws.mergeCells(rn, 1, rn, 6);
    }
    r.getCell(1).alignment = { vertical: 'middle', wrapText: true };
    r.getCell(4).alignment = { vertical: 'middle', wrapText: true };
    applyRowBorder(r);
  });

  const hdr = ws.addRow(['STT', 'Các mục nghiệm thu', 'Ý kiến', 'TVGS', 'TT', 'NTC']);
  hdr.height = 24;
  for (let c = 1; c <= 6; c++) {
    hdr.getCell(c).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFF1F5F9' } };
    hdr.getCell(c).font = { name: 'Times New Roman', size: 11, bold: true };
    hdr.getCell(c).alignment = { horizontal: 'center', vertical: 'middle' };
  }
  applyRowBorder(hdr);

  let runningStt = 0;
  for (const sec of (checklist.sections || [])) {
    const items = sec.items || [];
    const sr = ws.addRow([`${sec.title} (${items.length} mục)`]);
    ws.mergeCells(sr.number, 1, sr.number, 6);
    sr.getCell(1).fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFE2E8F0' } };
    sr.getCell(1).font = { name: 'Times New Roman', size: 11, bold: true };
    applyRowBorder(sr);

    for (const it of items) {
      runningStt += 1;
      const stt = it.stt || String(runningStt);
      const ir = ws.addRow([stt, it.content || '', it.opinion || '', it.tvgsStatus || '', it.ttStatus || '', it.ntcStatus || '']);
      ir.getCell(1).alignment = { horizontal: 'center', vertical: 'middle' };
      ir.getCell(2).alignment = { vertical: 'middle', wrapText: true };
      ir.getCell(3).alignment = { vertical: 'middle', wrapText: true };
      ir.getCell(4).alignment = { horizontal: 'center', vertical: 'middle' };
      ir.getCell(5).alignment = { horizontal: 'center', vertical: 'middle' };
      ir.getCell(6).alignment = { horizontal: 'center', vertical: 'middle' };
      applyRowBorder(ir);

      const imgs = Array.isArray(it.images) ? it.images.filter((x) => typeof x === 'string' && x.startsWith('data:image/')) : [];
      if (imgs.length > 0) {
        const capRow = ws.addRow([`Hình ảnh hiện trường minh họa - Mục #${stt}:`]);
        ws.mergeCells(capRow.number, 1, capRow.number, 6);
        capRow.getCell(1).font = { name: 'Times New Roman', size: 10, italic: true };
        applyRowBorder(capRow);

        for (let i = 0; i < imgs.length; i += 2) {
          const imgRow = ws.addRow(['']);
          imgRow.height = 145;
          ws.mergeCells(imgRow.number, 1, imgRow.number, 6);
          applyRowBorder(imgRow);
          const pair = imgs.slice(i, i + 2);
          pair.forEach((dataUrl, pIdx) => {
            const ext = dataUrl.includes('image/png') ? 'png' : 'jpeg';
            const imgId = wb.addImage({ base64: dataUrl, extension: ext });
            ws.addImage(imgId, {
              tl: { col: pIdx === 0 ? 0.3 : 2.3, row: imgRow.number - 1 + 0.08 },
              ext: { width: 220, height: 170 },
            });
          });
        }
      }
    }
  }

  const noteRow = ws.addRow(['Ghi chú: P: Đạt yêu cầu; NC: Không đạt yêu cầu; N: Không kiểm tra; NA: Không áp dụng']);
  ws.mergeCells(noteRow.number, 1, noteRow.number, 6);
  applyRowBorder(noteRow);

  const concRow = ws.addRow([`Ý kiến nhận xét / Kết luận nghiệm thu:\n${checklist.conclusion || ''}`]);
  concRow.height = 65;
  ws.mergeCells(concRow.number, 1, concRow.number, 6);
  concRow.getCell(1).alignment = { vertical: 'top', wrapText: true };
  applyRowBorder(concRow);

  const tvgsName = checklist.tvgsUnitName || projectSettings.supervisionConsultant || projectSettings.investor || 'TVGS';
  const ttName = checklist.generalContractorUnitName || projectSettings.generalContractor || 'Tổng thầu';
  const ntcName = checklist.contractorUnitName || 'Nhà thầu';
  const sigRow = ws.addRow([
    `${tvgsName}\n(Ký, ghi rõ họ tên)\n\n\n${checklist.tvgsSignerName || ''}${checklist.tvgsSignerTitle ? `\n(${checklist.tvgsSignerTitle})` : ''}`,
    '',
    `${ttName}\n(Ký, ghi rõ họ tên)\n\n\n${checklist.generalContractorSignerName || ''}${checklist.generalContractorSignerTitle ? `\n(${checklist.generalContractorSignerTitle})` : ''}`,
    '',
    `${ntcName}\n(Ký, ghi rõ họ tên)\n\n\n${checklist.contractorSignerName || ''}${checklist.contractorSignerTitle ? `\n(${checklist.contractorSignerTitle})` : ''}`,
    '',
  ]);
  sigRow.height = 95;
  ws.mergeCells(sigRow.number, 1, sigRow.number, 2);
  ws.mergeCells(sigRow.number, 3, sigRow.number, 4);
  ws.mergeCells(sigRow.number, 5, sigRow.number, 6);
  [1, 3, 5].forEach((c) => {
    sigRow.getCell(c).alignment = { horizontal: 'center', vertical: 'top', wrapText: true };
    sigRow.getCell(c).font = { name: 'Times New Roman', size: 11, bold: true };
  });
  applyRowBorder(sigRow);

  const outBuf = await wb.xlsx.writeBuffer();
  const blob = new Blob([outBuf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  const safeNo = String(checklist.reportNo || checklist.title || 'Checklist').replace(/[\/\\?%*:|"<>]/g, '_').slice(0, 60);
  a.href = url;
  a.download = `${safeNo}.xlsx`;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
}
