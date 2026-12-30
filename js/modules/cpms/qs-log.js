/**
 * MAIO CPMS — Nhật ký làm việc hồ sơ & Thống kê KPI cán bộ QS (Theo Tuần / Theo Tháng)
 */

const MANUAL_LOG_KEY = 'maio_cpms_qs_manual_logs_v1';

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function normStr(s) {
  return String(s ?? '')
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .replace(/đ/g, 'd')
    .replace(/Đ/g, 'D')
    .toLowerCase()
    .trim();
}

function pad2(n) {
  return String(n).padStart(2, '0');
}

function todayIso() {
  const d = new Date();
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function toIsoDate(val) {
  if (!val) return '';
  if (val instanceof Date && !Number.isNaN(val.getTime())) {
    return `${val.getFullYear()}-${pad2(val.getMonth() + 1)}-${pad2(val.getDate())}`;
  }
  const s = String(val).trim();
  const iso = s.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (iso) return `${iso[1]}-${iso[2]}-${iso[3]}`;
  const dmy = s.match(/^(\d{1,2})[\/\-](\d{1,2})[\/\-](\d{4})/);
  if (dmy) return `${dmy[3]}-${pad2(dmy[2])}-${pad2(dmy[1])}`;
  const parsed = new Date(s);
  if (!Number.isNaN(parsed.getTime())) {
    return `${parsed.getFullYear()}-${pad2(parsed.getMonth() + 1)}-${pad2(parsed.getDate())}`;
  }
  return '';
}

function fmtVN(iso) {
  const s = toIsoDate(iso);
  if (!s) return '—';
  const [y, m, d] = s.split('-');
  return `${d}/${m}/${y}`;
}

function fmtShortVN(iso) {
  const s = toIsoDate(iso);
  if (!s) return '—';
  const [, m, d] = s.split('-');
  return `${d}/${m}`;
}

function diffDaysIso(fromIso, toIso) {
  const a = toIsoDate(fromIso);
  const b = toIsoDate(toIso);
  if (!a || !b) return null;
  const da = new Date(`${a}T00:00:00`);
  const db = new Date(`${b}T00:00:00`);
  if (Number.isNaN(da.getTime()) || Number.isNaN(db.getTime())) return null;
  const diff = Math.round((db.getTime() - da.getTime()) / 86400000);
  return diff >= 0 ? diff : 0;
}

function getMondayIso(refIso) {
  const d = new Date(`${toIsoDate(refIso) || todayIso()}T00:00:00`);
  if (Number.isNaN(d.getTime())) return todayIso();
  const day = d.getDay();
  const diff = day === 0 ? -6 : 1 - day;
  d.setDate(d.getDate() + diff);
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function addDaysIso(iso, days) {
  const d = new Date(`${toIsoDate(iso) || todayIso()}T00:00:00`);
  d.setDate(d.getDate() + Number(days || 0));
  return `${d.getFullYear()}-${pad2(d.getMonth() + 1)}-${pad2(d.getDate())}`;
}

function getMonthRange(ym) {
  const [y, m] = String(ym || todayIso().slice(0, 7)).split('-').map(Number);
  const lastDay = new Date(y, m, 0).getDate();
  return {
    from: `${y}-${pad2(m)}-01`,
    to: `${y}-${pad2(m)}-${pad2(lastDay)}`,
  };
}

function loadManualLogs() {
  try {
    const raw = localStorage.getItem(MANUAL_LOG_KEY);
    const arr = raw ? JSON.parse(raw) : [];
    return Array.isArray(arr) ? arr : [];
  } catch (_) {
    return [];
  }
}

function saveManualLogs(list) {
  try {
    localStorage.setItem(MANUAL_LOG_KEY, JSON.stringify(list || []));
  } catch (_) {}
}

/**
 * Thu thập toàn bộ nhật ký làm việc hồ sơ QS từ Quản lý dự án
 */
export function collectQsWorkEvents(mgr) {
  const contracts = Array.isArray(mgr?.contracts) ? mgr.contracts : [];
  const documents = Array.isArray(mgr?.documents) ? mgr.documents : [];
  const payments = Array.isArray(mgr?.payments) ? mgr.payments : [];
  const contractMap = new Map(contracts.map((c) => [c.id, c]));

  const stepLabels = new Map((mgr?.getDocProcessSteps?.() || []).map((s) => [s.key, s.label]));
  const events = [];

  const checkKeys = new Set(['soft_received', 'hard_received', 'checking_qty', 'request_revision']);
  const confirmKeys = new Set(['sent_tb', 'bdh_confirmed', 'transferred_next_step', 'sent_tvgs', 'tvgs_confirmed']);

  documents.forEach((doc) => {
    const ctr = contractMap.get(doc.contract_id);
    const group = String(ctr?.group || doc.group || 'B').toUpperCase();
    const docCode = doc.doc_no || doc.title || doc.name || doc.doc_number || doc.id || 'Hồ sơ';
    let dtype = String(doc.category || doc.doc_type || doc.type || '').toUpperCase().trim();
    const codeUp = String(docCode).toUpperCase();
    const tokens = codeUp.split(/[.\-_\/\s]+/).filter(Boolean);
    const hasTok = (kw) => tokens.some((t) => t === kw || new RegExp(`^${kw}\\d+$`).test(t));

    // Bỏ qua CON và APP nếu là loại hợp đồng / phụ lục thuần túy
    if (dtype === 'CON' || dtype === 'APP' || dtype === 'CONTRACT') return;

    if (hasTok('FS')) dtype = 'FS';
    else if (hasTok('TT')) dtype = 'TT';
    else if (hasTok('VT')) dtype = 'VT';
    else if (hasTok('VO')) dtype = 'VO';
    else if (hasTok('IPC') || codeUp.includes('IPC')) dtype = 'IPC';

    // Chỉ thống kê IPC, TT, VT, FS (thanh toán) và VO (hồ sơ khác); bỏ qua CON, APP, CV, NOTE, RFA...
    const isPaymentDoc = dtype === 'IPC' || dtype === 'TT' || dtype === 'VT' || dtype === 'FS';
    const isVoDoc = dtype === 'VO';
    if (!isPaymentDoc && !isVoDoc) return;

    const partner = ctr?.company_b || ctr?.party_b || doc.partner || '';
    const contractNo = ctr?.contract_no || doc.contract_no || '';
    let companyCode = String(ctr?.code_b || ctr?.company_code || mgr?.getCompanyCodeByName?.(partner, group) || '').toUpperCase().trim();
    if (!companyCode && tokens.length >= 3 && /^\d{6}$/.test(tokens[0])) {
      const cand = tokens[2];
      if (cand && cand !== 'IPC' && cand !== 'TT' && cand !== 'VT' && cand !== 'FS' && cand !== 'VO') companyCode = cand;
    }

    const classifyDocAction = () => {
      if (isVoDoc) {
        return { kpiGroup: 'other_doc', kpiLabel: group === 'A' ? 'Hồ sơ khác - CĐT (VO)' : 'Hồ sơ khác (VO)' };
      }
      if (group === 'A') {
        return { kpiGroup: 'cdt_ipc', kpiLabel: `HS thanh toán với CĐT (${dtype})` };
      }
      return { kpiGroup: 'ntp_check', kpiLabel: `HS TT Nhà thầu phụ (${dtype})` };
    };

    const hist = Array.isArray(doc.process_history) ? doc.process_history : [];
    const softHistDates = hist.filter((h) => h.key === 'soft_received').map((h) => toIsoDate(h.timestamp)).filter(Boolean).sort();
    const hardHistDates = hist.filter((h) => h.key === 'hard_received').map((h) => toIsoDate(h.timestamp)).filter(Boolean).sort();
    const softDate = softHistDates[0] || '';
    const hardDate = hardHistDates[0] || '';
    const detailProcessedDate = toIsoDate(typeof mgr?.getDocReceivedDate === 'function' ? mgr.getDocReceivedDate(doc, ctr) : (doc.received_date || doc.start_date)) || toIsoDate(doc.processed_date);
    // Nếu lịch sử không có ngày nhận bản cứng -> mặc định ngày tiếp nhận là ngày nhận / xử lý hồ sơ trong chi tiết hồ sơ
    const actualReceiveDate = hardDate || detailProcessedDate || '';
    const stLower = String(doc.status || '').trim().toLowerCase();
    const isReturnedStatus = ['returned', 'return', 'trả lại', 'canceled', 'cancelled', 'hủy', 'đã hủy', 'rejected', 'reject', 'từ chối'].includes(stLower) || stLower.startsWith('cancel');
    const isRevisionStatus = stLower === 'yêu cầu sửa' || stLower === 'revising' || stLower === 'revision' || stLower.includes('yc sửa') || stLower.includes('làm lại');
    const hasRevisionInHist = hist.some((h) => h.key === 'request_revision');
    const isDoneStatus = !isReturnedStatus && !isRevisionStatus && (
      typeof mgr?.isDocCompleted === 'function'
        ? mgr.isDocCompleted(doc)
        : ['approved', 'completed', 'done', 'hoàn thành', 'phê duyệt', 'chấp thuận', 'closed', 'accepted'].includes(stLower)
    );
    const rawCompleted = isDoneStatus
      ? (typeof mgr?.getDocCompletedDate === 'function' ? mgr.getDocCompletedDate(doc, ctr) : (doc.return_date || doc.due_date || doc.completed_date || doc.processed_date))
      : doc.completed_date;
    const doneDate = (isDoneStatus || doc.completed_date) ? toIsoDate(rawCompleted || doc.completed_date || doc.return_date || doc.due_date || doc.processed_date) : '';
    const returnedDate = isReturnedStatus
      ? (toIsoDate(doc.return_date || doc.completed_date || (typeof mgr?.getDocCompletedDate === 'function' ? mgr.getDocCompletedDate(doc, ctr) : '')) || '')
      : '';

    hist.forEach((h) => {
      const iso = toIsoDate(h.timestamp);
      if (!iso) return;
      const cls = classifyDocAction();
      events.push({
        id: `doc-h-${doc.id}-${h.key}-${iso}`,
        date: iso,
        time: h.timestamp ? String(h.timestamp).slice(11, 16) : '',
        source: 'history',
        docId: doc.id,
        contractId: doc.contract_id,
        docCode,
        docType: dtype || 'OTHER',
        group,
        companyCode,
        contractNo,
        partner,
        action: stepLabels.get(h.key) || h.label || h.key,
        kpiGroup: cls.kpiGroup,
        kpiLabel: cls.kpiLabel,
        isDoneEvent: false,
        isReminderDone: isDoneStatus,
        isReturnedDoc: isReturnedStatus,
        isRevisionEvent: h.key === 'request_revision',
        isRevisionDoc: isRevisionStatus || hasRevisionInHist,
        softDate,
        hardDate,
        actualReceiveDate,
        doneDate,
        returnedDate,
        status: doc.status || '',
        note: h.note || doc.note || '',
      });
    });

    // Nếu không có ngày nhận bản cứng trong lịch sử, mặc định ghi nhận tiếp nhận theo ngày xử lý trong chi tiết hồ sơ
    if (!hardDate && detailProcessedDate && !hist.some((h) => toIsoDate(h.timestamp) === detailProcessedDate && (h.key === 'hard_received' || checkKeys.has(h.key)))) {
      const cls = classifyDocAction();
      events.push({
        id: `doc-rcv-${doc.id}-${detailProcessedDate}`,
        date: detailProcessedDate,
        time: '',
        source: 'doc_date',
        docId: doc.id,
        contractId: doc.contract_id,
        docCode,
        docType: dtype || 'OTHER',
        group,
        companyCode,
        contractNo,
        partner,
        action: 'Tiếp nhận / Xử lý hồ sơ (theo chi tiết HS)',
        kpiGroup: cls.kpiGroup,
        kpiLabel: cls.kpiLabel,
        isDoneEvent: false,
        isReminderDone: isDoneStatus,
        isReturnedDoc: isReturnedStatus,
        isRevisionEvent: false,
        isRevisionDoc: isRevisionStatus || hasRevisionInHist,
        softDate,
        hardDate,
        actualReceiveDate,
        doneDate,
        returnedDate,
        status: doc.status || '',
        note: doc.note || '',
      });
    }

    // Ngày hoàn thành chỉ tính theo completed_date / trạng thái Approved-Completed (không tính theo ngày chuyển trả hồ sơ)
    if (doneDate) {
      const cls = classifyDocAction();
      events.push({
        id: `doc-done-${doc.id}-${doneDate}`,
        date: doneDate,
        time: '',
        source: 'doc_date',
        docId: doc.id,
        contractId: doc.contract_id,
        docCode,
        docType: dtype || 'OTHER',
        group,
        companyCode,
        contractNo,
        partner,
        action: isDoneStatus ? 'Hoàn thành / Phê duyệt (Approved)' : 'Hoàn thành hồ sơ (Completed)',
        kpiGroup: cls.kpiGroup,
        kpiLabel: cls.kpiLabel,
        isDoneEvent: true,
        softDate,
        hardDate,
        actualReceiveDate,
        doneDate,
        returnedDate,
        status: doc.status || '',
        note: doc.note || '',
      });
    }
  });

  // Nhật ký thủ công của cán bộ QS
  loadManualLogs().forEach((m) => {
    const mDate = toIsoDate(m.date);
    if (!mDate) return;
    events.push({
      id: m.id,
      date: mDate,
      time: '',
      source: 'manual',
      docCode: m.docCode || 'Tự nhập',
      docType: 'MANUAL',
      group: '',
      contractNo: m.contractNo || '',
      partner: m.partner || '',
      action: m.action || '',
      kpiGroup: m.kpiGroup || 'other_doc',
      kpiLabel: m.kpiLabel || 'Hồ sơ khác',
      status: 'Đã ghi',
      note: m.note || '',
      isManual: true,
    });
  });

  events.sort((a, b) => (b.date + (b.time || '')).localeCompare(a.date + (a.time || '')));
  return events;
}

function isCompletedEvent(ev) {
  if (!ev) return false;
  if (ev.isDoneEvent || ev.isReminderDone) return true;
  if (String(ev.id || '').startsWith('doc-done-')) return true;
  return false;
}

function groupEventsByDoc(events) {
  const map = new Map();
  events.forEach((ev) => {
    const key = ev.docId ? `doc:${ev.docId}` : `code:${ev.docCode || ev.id}`;
    if (!map.has(key)) map.set(key, []);
    map.get(key).push(ev);
  });

  const grouped = [];
  map.forEach((list, key) => {
    const asc = [...list].sort((a, b) => {
      const ka = `${a.date} ${a.time || '00:00'}`;
      const kb = `${b.date} ${b.time || '00:00'}`;
      return ka.localeCompare(kb);
    });
    const latest = asc[asc.length - 1];
    const uniqueDates = new Set(asc.map((x) => x.date));
    const multiDate = uniqueDates.size > 1;

    const actionSteps = [];
    asc.forEach((x) => {
      const prefix = multiDate ? `[${fmtShortVN(x.date)}] ` : '';
      const txt = `${prefix}${x.action}`.trim();
      if (actionSteps[actionSteps.length - 1] !== txt) actionSteps.push(txt);
    });

    const kpiGroups = new Set(asc.map((x) => x.kpiGroup));
    const kpiLabels = [];
    asc.forEach((x) => {
      if (x.kpiLabel && !kpiLabels.includes(x.kpiLabel)) kpiLabels.push(x.kpiLabel);
    });

    const notes = [];
    asc.forEach((x) => {
      const n = String(x.note || '').trim();
      if (n && !notes.includes(n)) notes.push(n);
    });

    const isCompleted = asc.some(isCompletedEvent);
    const isReturnedDoc = asc.some((x) => x.isReturnedDoc);
    const isRevisionDoc = asc.some((x) => x.isRevisionEvent || x.isRevisionDoc);
    const manualItem = asc.find((x) => x.isManual);
    const softDate = asc.find((x) => x.softDate)?.softDate || '';
    const hardDate = asc.find((x) => x.hardDate)?.hardDate || '';
    const actualReceiveDate = asc.find((x) => x.actualReceiveDate)?.actualReceiveDate || '';
    const doneDate = asc.find((x) => x.doneDate)?.doneDate || '';
    const returnedDate = asc.find((x) => x.returnedDate)?.returnedDate || (isReturnedDoc ? latest.date : '');
    const processingDays = actualReceiveDate
      ? diffDaysIso(actualReceiveDate, (isCompleted && doneDate) ? doneDate : todayIso())
      : null;

    grouped.push({
      key,
      id: latest.id,
      date: latest.date,
      time: latest.time || '',
      firstDate: asc[0].date,
      softDate,
      hardDate,
      actualReceiveDate,
      doneDate,
      returnedDate,
      processingDays,
      docId: latest.docId || '',
      docCode: latest.docCode || '',
      docType: latest.docType || '',
      group: latest.group || '',
      companyCode: asc.find((x) => x.companyCode)?.companyCode || '',
      contractNo: asc.find((x) => x.contractNo)?.contractNo || '',
      partner: asc.find((x) => x.partner)?.partner || '',
      kpiGroup: latest.kpiGroup,
      kpiGroups,
      kpiLabel: kpiLabels.join(' / '),
      action: actionSteps.join(' → '),
      note: notes.join('\n'),
      status: latest.status || '',
      isCompleted,
      isReturnedDoc,
      isRevisionDoc,
      isManual: Boolean(manualItem),
      manualId: manualItem?.id || '',
    });
  });

  grouped.sort((a, b) => {
    const ka = `${b.date} ${b.time || '00:00'}`;
    const kb = `${a.date} ${a.time || '00:00'}`;
    return ka.localeCompare(kb);
  });
  return grouped;
}

function formatCompletedPaymentSummaryItem(docRow, includeCompanyCode) {
  const code = String(docRow.docCode || '');
  const ctrNo = String(docRow.contractNo || '');
  const dtype = String(docRow.docType || 'IPC').toUpperCase();
  const srcText = `${ctrNo} ${code}`;

  let appLabel = '';
  const appMatch = srcText.match(/\b(?:APP|PLHD|PLHĐ|PHỤ\s*LỤC|PHU\s*LUC)[\s\-_.:]*(\d{1,3})\b/i);
  if (appMatch) {
    appLabel = `PLHD ${appMatch[1].padStart(2, '0')}`;
  } else {
    const pkgMatch = srcText.match(/\bPKG[\s\-_.:]*(\d{1,3})\b/i);
    if (pkgMatch) appLabel = `PKG ${pkgMatch[1].padStart(2, '0')}`;
  }

  const seqMatch = code.match(/(\d+)\s*$/);
  const seqStr = seqMatch ? String(Number(seqMatch[1])).padStart(2, '0') : '';
  const docLabel = seqStr ? `${dtype} ${seqStr}` : dtype;

  const prefixParts = [];
  if (includeCompanyCode && docRow.companyCode) prefixParts.push(docRow.companyCode);
  if (appLabel) prefixParts.push(appLabel);

  return prefixParts.length ? `[${prefixParts.join(' - ')}] ${docLabel}` : docLabel;
}

function summarizeEventsForRange(events, fromIso, toIso) {
  const inRange = events.filter((e) => e.date >= fromIso && e.date <= toIso);
  const allDocs = groupEventsByDoc(events);

  const periodDocs = [];
  allDocs.forEach((d) => {
    const recDate = [d.softDate, d.hardDate, d.actualReceiveDate].filter(Boolean).sort()[0] || d.firstDate || '';
    const doneDate = d.doneDate || '';
    const retDate = d.returnedDate || d.date || recDate;
    // Hồ sơ đã hoàn thành hoặc đã trả lại từ kỳ trước không tính là tồn đọng lũy kế sang kỳ sau
    const isCarriedOver = Boolean(
      recDate && recDate < fromIso
      && (!d.isCompleted || !doneDate || doneDate >= fromIso)
      && (!d.isReturnedDoc || !retDate || retDate >= fromIso)
    );
    const isReceivedInPeriod = Boolean(recDate && recDate >= fromIso && recDate <= toIso);
    const hasActivityInPeriod = inRange.some((e) => (e.docId ? `doc:${e.docId}` : `code:${e.docCode || e.id}`) === d.key);

    if (!isCarriedOver && !isReceivedInPeriod && !hasActivityInPeriod) return;

    const isDoneInPeriod = Boolean(
      d.isCompleted && (
        (doneDate && doneDate >= fromIso && doneDate <= toIso)
        || (isReceivedInPeriod && (!doneDate || doneDate < recDate))
      )
    );
    const isReturnedInPeriod = Boolean(
      (isCarriedOver || isReceivedInPeriod)
      && !isDoneInPeriod
      && d.isReturnedDoc
      && (
        (retDate && retDate >= fromIso && retDate <= toIso)
        || (!d.returnedDate && hasActivityInPeriod)
      )
    );

    // Trong bảng nhật ký: hiển thị hồ sơ đang xử lý; hồ sơ đã hoàn thành hoặc đã trả lại chỉ hiển thị khi phát sinh/hoàn thành/trả lại trong kỳ được chọn
    if (d.isReturnedDoc && !isReceivedInPeriod && !isReturnedInPeriod && !hasActivityInPeriod) return;
    if (d.isCompleted && !isDoneInPeriod && doneDate && doneDate < fromIso) return;

    periodDocs.push({
      ...d,
      recDate,
      isCarriedOver,
      isReceivedInPeriod,
      isDoneInPeriod,
      isReturnedInPeriod,
    });
  });

  // Lọc lại các thao tác trong kỳ để hiển thị cột Nội dung công việc chi tiết đúng kỳ
  const inRangeByKey = new Map();
  groupEventsByDoc(inRange).forEach((g) => inRangeByKey.set(g.key, g));
  const allHistByKey = new Map();
  events.forEach((e) => {
    if (e.source !== 'history') return;
    const k = e.docId ? `doc:${e.docId}` : `code:${e.docCode || e.id}`;
    if (!allHistByKey.has(k)) allHistByKey.set(k, []);
    allHistByKey.get(k).push(e);
  });

  const groupedAll = periodDocs.map((d) => {
    const gIn = inRangeByKey.get(d.key);
    const docHist = (allHistByKey.get(d.key) || []).slice().sort((a, b) =>
      `${a.date} ${a.time || '00:00'}`.localeCompare(`${b.date} ${b.time || '00:00'}`)
    );
    const latestHist = docHist.length ? docHist[docHist.length - 1] : null;
    const revInRange = inRange.some((e) => (e.docId ? `doc:${e.docId}` : `code:${e.docCode || e.id}`) === d.key && e.isRevisionEvent);
    // Chỉ tính Yêu cầu làm lại nếu chưa hoàn thành/trả lại VÀ chưa có cập nhật mới hơn sau lần YC sửa
    const isActiveRevision = Boolean(
      !d.isCompleted && !d.isDoneInPeriod && !d.isReturnedDoc && (
        (revInRange && (!latestHist || latestHist.isRevisionEvent))
        || (d.isRevisionDoc && d.isReceivedInPeriod && (!latestHist || latestHist.isRevisionEvent))
      )
    );
    return gIn
      ? { ...gIn, isCompleted: d.isDoneInPeriod, isCarriedOver: d.isCarriedOver, isReceivedInPeriod: d.isReceivedInPeriod, isReturnedDoc: d.isReturnedDoc, isRevisionInPeriod: isActiveRevision }
      : { ...d, isCompleted: d.isDoneInPeriod, isRevisionInPeriod: isActiveRevision };
  });

  const calcStats = (list) => {
    const carriedOver = list.filter((d) => d.isCarriedOver).length;
    const received = list.filter((d) => d.isReceivedInPeriod).length;
    const completed = list.filter((d) => (d.isCarriedOver || d.isReceivedInPeriod) && d.isDoneInPeriod).length;
    const returned = list.filter((d) => d.isReturnedInPeriod).length;
    const remaining = Math.max(0, carriedOver + received - completed - returned);
    return { carriedOver, received, completed, returned, remaining };
  };

  const cdtList = periodDocs.filter((d) => d.kpiGroups.has('cdt_ipc'));
  const ntpList = periodDocs.filter((d) => !d.kpiGroups.has('cdt_ipc') && d.kpiGroups.has('ntp_check'));
  const otherList = periodDocs.filter((d) => !d.kpiGroups.has('cdt_ipc') && !d.kpiGroups.has('ntp_check'));

  const cdtStats = calcStats(cdtList);
  const ntpStats = calcStats(ntpList);
  const otherStats = calcStats(otherList);
  const totalStats = calcStats(periodDocs);

  const countByType = (list) => ({
    IPC: list.filter((d) => d.docType === 'IPC').length,
    TT: list.filter((d) => d.docType === 'TT').length,
    VT: list.filter((d) => d.docType === 'VT').length,
    FS: list.filter((d) => d.docType === 'FS').length,
    total: list.length,
  });

  const cdtDoneList = cdtList.filter((d) => (d.isCarriedOver || d.isReceivedInPeriod) && d.isDoneInPeriod);
  const cdtDoneByType = countByType(cdtDoneList);

  const sortNatural = (a, b) => a.localeCompare(b, 'vi', { numeric: true });
  const cdtDoneLabels = cdtDoneList
    .filter((d) => ['IPC', 'TT', 'VT', 'FS'].includes(d.docType))
    .map((d) => formatCompletedPaymentSummaryItem(d, false))
    .sort(sortNatural);

  const ntpDoneList = ntpList.filter((d) => (d.isCarriedOver || d.isReceivedInPeriod) && d.isDoneInPeriod);
  const ntpDoneByType = countByType(ntpDoneList);
  const ntpDoneLabels = ntpDoneList
    .filter((d) => ['IPC', 'TT', 'VT', 'FS'].includes(d.docType))
    .map((d) => formatCompletedPaymentSummaryItem(d, true))
    .sort(sortNatural);

  const voDoneList = otherList.filter((d) => (d.isCarriedOver || d.isReceivedInPeriod) && d.isDoneInPeriod && d.docType === 'VO');
  const voDoneByGroup = {
    A: voDoneList.filter((d) => d.group === 'A').length,
    B: voDoneList.filter((d) => d.group !== 'A').length,
    total: voDoneList.length,
  };
  const voDoneLabels = voDoneList
    .map((d) => formatCompletedPaymentSummaryItem(d, d.group !== 'A'))
    .sort(sortNatural);

  // Chỉ thống kê hồ sơ thanh toán NHÓM B (Nhà thầu phụ) phát sinh trả lại / yêu cầu làm lại TRONG khoảng thời gian được chọn
  const inRangeKeys = new Set(inRange.map((e) => (e.docId ? `doc:${e.docId}` : `code:${e.docCode || e.id}`)));
  const ntpPaymentActiveInPeriod = groupedAll.filter((d) =>
    d.group !== 'A'
    && d.kpiGroups.has('ntp_check')
    && ['IPC', 'TT', 'VT', 'FS'].includes(d.docType)
    && inRangeKeys.has(d.key)
  );
  const returnedPaymentList = ntpPaymentActiveInPeriod.filter((d) => d.isReturnedDoc);
  const revisionPaymentList = ntpPaymentActiveInPeriod.filter((d) => !d.isReturnedDoc && !d.isCompleted && d.isRevisionInPeriod);
  const returnedPaymentLabels = returnedPaymentList.map((d) => formatCompletedPaymentSummaryItem(d, true)).sort(sortNatural);
  const revisionPaymentLabels = revisionPaymentList.map((d) => formatCompletedPaymentSummaryItem(d, true)).sort(sortNatural);

  const fsCount = new Set(inRange.filter((e) => e.docType === 'FS').map((e) => e.docId || e.docCode)).size;
  const voCount = new Set(inRange.filter((e) => e.docType === 'VO').map((e) => e.docId || e.docCode)).size;

  return {
    inRange,
    groupedAll,
    rowCounts: {
      all: groupedAll.length,
      cdt_ipc: cdtList.length,
      ntp_check: ntpList.length,
      other_doc: otherList.length,
    },
    cdtStats,
    ntpStats,
    otherStats,
    totalStats,
    cdtDoneByType,
    cdtDoneLabels,
    ntpDoneByType,
    ntpDoneCount: ntpDoneList.length,
    ntpDoneLabels,
    voDoneByGroup,
    voDoneLabels,
    returnedPaymentCount: returnedPaymentList.length,
    returnedPaymentLabels,
    revisionPaymentCount: revisionPaymentList.length,
    revisionPaymentLabels,
    totalDocs: totalStats.received,
    processingDocs: totalStats.remaining,
    completedDocs: totalStats.completed,
    cdtIpc: cdtStats.received,
    ntpCheck: ntpStats.received,
    ntpConfirm: ntpStats.completed,
    otherDoc: otherStats.received,
    fsCount,
    voCount,
  };
}

export function renderQsWorkLogTab(mgr, container) {
  if (!container) return;

  if (!mgr.qsLogState) {
    const curMonth = todayIso().slice(0, 7);
    mgr.qsLogState = {
      periodMode: 'month', // 'week' | 'month' | 'custom'
      month: curMonth,
      weekStart: getMondayIso(todayIso()),
      fromDate: getMonthRange(curMonth).from,
      toDate: getMonthRange(curMonth).to,
      groupFilter: 'all',
      search: '',
    };
  }
  const st = mgr.qsLogState;

  let rangeFrom = st.fromDate;
  let rangeTo = st.toDate;
  let periodTitle = '';
  if (st.periodMode === 'week') {
    rangeFrom = st.weekStart;
    rangeTo = addDaysIso(st.weekStart, 6);
    periodTitle = `Tuần ${fmtVN(rangeFrom)} – ${fmtVN(rangeTo)}`;
  } else if (st.periodMode === 'month') {
    const r = getMonthRange(st.month);
    rangeFrom = r.from;
    rangeTo = r.to;
    const [y, m] = st.month.split('-');
    periodTitle = `Tháng ${m}/${y}`;
  } else {
    periodTitle = `${fmtVN(rangeFrom)} – ${fmtVN(rangeTo)}`;
  }

  const allEvents = collectQsWorkEvents(mgr);
  const summary = summarizeEventsForRange(allEvents, rangeFrom, rangeTo);

  // Bảng phân rã theo từng tuần trong khoảng thời gian đang xem
  const weekBuckets = [];
  let wCursor = getMondayIso(rangeFrom);
  while (wCursor <= rangeTo) {
    const wEnd = addDaysIso(wCursor, 6);
    const effFrom = wCursor < rangeFrom ? rangeFrom : wCursor;
    const effTo = wEnd > rangeTo ? rangeTo : wEnd;
    const wSum = summarizeEventsForRange(allEvents, effFrom, effTo);
    weekBuckets.push({
      label: `${fmtVN(effFrom).slice(0, 5)} – ${fmtVN(effTo).slice(0, 5)}`,
      from: effFrom,
      to: effTo,
      ...wSum,
    });
    wCursor = addDaysIso(wCursor, 7);
  }

  const qNorm = normStr(st.search);
  const filteredRows = summary.groupedAll.filter((e) => {
    if (st.groupFilter !== 'all' && !e.kpiGroups.has(st.groupFilter)) return false;
    if (!qNorm) return true;
    return normStr(`${e.docCode} ${e.contractNo} ${e.partner} ${e.action} ${e.note} ${e.kpiLabel}`).includes(qNorm);
  });

  container.innerHTML = `
    <div style="display:flex; flex-direction:column; gap:12px;">
      <!-- Thanh điều khiển kỳ thống kê -->
      <div class="office-card" style="padding:12px 14px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:10px;">
          <div style="display:flex; flex-wrap:wrap; align-items:center; gap:8px;">
            <div style="display:inline-flex; background:var(--bg-card-subtle); padding:3px; border-radius:8px; border:1px solid var(--border-color); gap:4px;">
              <button type="button" class="button button-sm ${st.periodMode === 'week' ? 'button-primary' : 'button-outline'}" data-qs-pmode="week" style="border:none;">Theo Tuần</button>
              <button type="button" class="button button-sm ${st.periodMode === 'month' ? 'button-primary' : 'button-outline'}" data-qs-pmode="month" style="border:none;">Theo Tháng</button>
              <button type="button" class="button button-sm ${st.periodMode === 'custom' ? 'button-primary' : 'button-outline'}" data-qs-pmode="custom" style="border:none;">Tùy chọn</button>
            </div>
            ${st.periodMode === 'week' ? `
              <button type="button" id="btn-qs-prev-period" class="button button-outline button-sm" title="Tuần trước"><i class="fa-solid fa-chevron-left"></i></button>
              <input type="date" id="inp-qs-week" value="${esc(st.weekStart)}" style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px;">
              <button type="button" id="btn-qs-next-period" class="button button-outline button-sm" title="Tuần sau"><i class="fa-solid fa-chevron-right"></i></button>
            ` : st.periodMode === 'month' ? `
              <button type="button" id="btn-qs-prev-period" class="button button-outline button-sm" title="Tháng trước"><i class="fa-solid fa-chevron-left"></i></button>
              <input type="month" id="inp-qs-month" value="${esc(st.month)}" style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px;">
              <button type="button" id="btn-qs-next-period" class="button button-outline button-sm" title="Tháng sau"><i class="fa-solid fa-chevron-right"></i></button>
            ` : `
              <input type="date" id="inp-qs-from" value="${esc(st.fromDate)}" style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px;">
              <span>→</span>
              <input type="date" id="inp-qs-to" value="${esc(st.toDate)}" style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px;">
            `}
            <span style="font-size:0.8rem; color:var(--text-muted);">Kỳ: <strong>${esc(periodTitle)}</strong></span>
          </div>

          <div style="display:flex; flex-wrap:wrap; gap:8px;">
            <button type="button" id="btn-qs-add-manual" class="button button-outline button-sm"><i class="fa-solid fa-plus"></i> Ghi thêm việc</button>
            <button type="button" id="btn-qs-sync-kpi" class="button button-primary button-sm" title="Đẩy số liệu thực hiện của 4 mục KPI vào phiếu KPI Mẫu 2027"><i class="fa-solid fa-paper-plane"></i> Nạp vào KPI Mẫu 2027</button>
            <button type="button" id="btn-qs-export-xlsx" class="button button-sm" style="background:#059669; color:#fff;"><i class="fa-solid fa-file-excel"></i> Xuất Excel Nhật ký</button>
          </div>
        </div>
      </div>

      <!-- 3 nhóm hồ sơ chính: Lũy kế kỳ trước / Tiếp nhận / Hoàn thành / Còn lại -->
      <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(290px, 1fr)); gap:10px;">
        <div class="office-card" style="padding:10px 14px; border-left:4px solid #2563eb;">
          <div style="font-size:0.76rem; color:var(--text-muted); font-weight:700;">1. HS thanh toán với CĐT (Nhóm A: IPC, TT, VT, FS)</div>
          <div style="display:flex; justify-content:space-between; align-items:baseline; margin-top:6px; gap:6px; font-size:0.78rem; flex-wrap:wrap;">
            <span title="Hồ sơ chưa hoàn thành từ kỳ trước chuyển sang">Kỳ trước: <strong style="font-size:1rem; color:#64748b;">${summary.cdtStats.carriedOver}</strong></span>
            <span>Tiếp nhận: <strong style="font-size:1.05rem; color:#2563eb;">${summary.cdtStats.received}</strong></span>
            <span>Hoàn thành: <strong style="font-size:1.05rem; color:#047857;">${summary.cdtStats.completed}</strong></span>
            <span>Còn lại: <strong style="font-size:1.05rem; color:#d97706;">${summary.cdtStats.remaining}</strong></span>
          </div>
        </div>
        <div class="office-card" style="padding:10px 14px; border-left:4px solid #0891b2;">
          <div style="font-size:0.76rem; color:var(--text-muted); font-weight:700;">2. HS thanh toán Nhà thầu phụ (Nhóm B: IPC, TT, VT, FS)</div>
          <div style="display:flex; justify-content:space-between; align-items:baseline; margin-top:6px; gap:6px; font-size:0.78rem; flex-wrap:wrap;">
            <span title="Hồ sơ chưa hoàn thành từ kỳ trước chuyển sang">Kỳ trước: <strong style="font-size:1rem; color:#64748b;">${summary.ntpStats.carriedOver}</strong></span>
            <span>Tiếp nhận: <strong style="font-size:1.05rem; color:#0891b2;">${summary.ntpStats.received}</strong></span>
            <span>Hoàn thành: <strong style="font-size:1.05rem; color:#047857;">${summary.ntpStats.completed}</strong></span>
            <span>Còn lại: <strong style="font-size:1.05rem; color:#d97706;">${summary.ntpStats.remaining}</strong></span>
          </div>
        </div>
        <div class="office-card" style="padding:10px 14px; border-left:4px solid #d97706;">
          <div style="font-size:0.76rem; color:var(--text-muted); font-weight:700;">3. Hồ sơ khác (VO, Ghi thêm...)</div>
          <div style="display:flex; justify-content:space-between; align-items:baseline; margin-top:6px; gap:6px; font-size:0.78rem; flex-wrap:wrap;">
            <span title="Hồ sơ chưa hoàn thành từ kỳ trước chuyển sang">Kỳ trước: <strong style="font-size:1rem; color:#64748b;">${summary.otherStats.carriedOver}</strong></span>
            <span>Tiếp nhận: <strong style="font-size:1.05rem; color:#475569;">${summary.otherStats.received}</strong></span>
            <span>Hoàn thành: <strong style="font-size:1.05rem; color:#047857;">${summary.otherStats.completed}</strong></span>
            <span>Còn lại: <strong style="font-size:1.05rem; color:#d97706;">${summary.otherStats.remaining}</strong></span>
          </div>
        </div>
      </div>

      <!-- Liệt kê các hồ sơ thanh toán ĐÃ HOÀN THÀNH của Nhóm A và Nhóm B -->
      <div class="office-card" style="padding:10px 14px; background:rgba(16, 185, 129, 0.08); border:1px solid rgba(16, 185, 129, 0.28); display:flex; flex-direction:column; gap:8px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">
          <div style="font-size:0.82rem; font-weight:700; color:#10b981;">
            <i class="fa-solid fa-circle-check"></i> Hồ sơ thanh toán đã hoàn thành với Chủ đầu tư (Nhóm A): <strong>${summary.cdtDoneByType.total} bộ</strong>
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:6px; font-size:0.78rem; align-items:center;">
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(16,185,129,0.4); color:#10b981;">IPC: <strong>${summary.cdtDoneByType.IPC}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(16,185,129,0.4); color:#10b981;">TT: <strong>${summary.cdtDoneByType.TT}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(16,185,129,0.4); color:#10b981;">VT: <strong>${summary.cdtDoneByType.VT}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(16,185,129,0.4); color:#10b981;">FS: <strong>${summary.cdtDoneByType.FS}</strong></span>
            ${summary.cdtDoneLabels.length ? `<button type="button" class="button button-outline button-sm btn-qs-copy-list" data-copy-text="${esc(summary.cdtDoneLabels.join('; '))}" style="padding:2px 8px; font-size:0.74rem;" title="Copy danh sách Nhóm A"><i class="fa-regular fa-copy"></i> Copy</button>` : ''}
          </div>
        </div>
        <div style="font-size:0.8rem; color:var(--text-main); background:var(--bg-card-subtle); padding:6px 10px; border-radius:6px; border:1px dashed rgba(16,185,129,0.35); line-height:1.45;">
          ${summary.cdtDoneLabels.length ? esc(summary.cdtDoneLabels.join('; ')) : '<span style="color:var(--text-muted);">Chưa có hồ sơ thanh toán Nhóm A hoàn thành trong kỳ.</span>'}
        </div>

        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-top:2px;">
          <div style="font-size:0.82rem; font-weight:700; color:#0ea5e9;">
            <i class="fa-solid fa-circle-check"></i> Hồ sơ thanh toán đã hoàn thành với Nhà thầu phụ (Nhóm B): <strong>${summary.ntpDoneCount} bộ</strong>
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:6px; font-size:0.78rem; align-items:center;">
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(14,165,233,0.4); color:#0ea5e9;">IPC: <strong>${summary.ntpDoneByType.IPC}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(14,165,233,0.4); color:#0ea5e9;">TT: <strong>${summary.ntpDoneByType.TT}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(14,165,233,0.4); color:#0ea5e9;">VT: <strong>${summary.ntpDoneByType.VT}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(14,165,233,0.4); color:#0ea5e9;">FS: <strong>${summary.ntpDoneByType.FS}</strong></span>
            ${summary.ntpDoneLabels.length ? `<button type="button" class="button button-outline button-sm btn-qs-copy-list" data-copy-text="${esc(summary.ntpDoneLabels.join('; '))}" style="padding:2px 8px; font-size:0.74rem;" title="Copy danh sách Nhóm B"><i class="fa-regular fa-copy"></i> Copy</button>` : ''}
          </div>
        </div>
        <div style="font-size:0.8rem; color:var(--text-main); background:var(--bg-card-subtle); padding:6px 10px; border-radius:6px; border:1px dashed rgba(14,165,233,0.35); line-height:1.45;">
          ${summary.ntpDoneLabels.length ? esc(summary.ntpDoneLabels.join('; ')) : '<span style="color:var(--text-muted);">Chưa có hồ sơ thanh toán Nhóm B hoàn thành trong kỳ.</span>'}
        </div>

        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-top:2px;">
          <div style="font-size:0.82rem; font-weight:700; color:#f59e0b;">
            <i class="fa-solid fa-circle-check"></i> Hồ sơ phát sinh (VO) đã hoàn thành: <strong>${summary.voDoneByGroup.total} bộ</strong>
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:6px; font-size:0.78rem; align-items:center;">
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(245,158,11,0.4); color:#f59e0b;">Nhóm A: <strong>${summary.voDoneByGroup.A}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(245,158,11,0.4); color:#f59e0b;">Nhóm B: <strong>${summary.voDoneByGroup.B}</strong></span>
            ${summary.voDoneLabels.length ? `<button type="button" class="button button-outline button-sm btn-qs-copy-list" data-copy-text="${esc(summary.voDoneLabels.join('; '))}" style="padding:2px 8px; font-size:0.74rem;" title="Copy danh sách VO"><i class="fa-regular fa-copy"></i> Copy</button>` : ''}
          </div>
        </div>
        <div style="font-size:0.8rem; color:var(--text-main); background:var(--bg-card-subtle); padding:6px 10px; border-radius:6px; border:1px dashed rgba(245,158,11,0.35); line-height:1.45;">
          ${summary.voDoneLabels.length ? esc(summary.voDoneLabels.join('; ')) : '<span style="color:var(--text-muted);">Chưa có hồ sơ VO hoàn thành trong kỳ.</span>'}
        </div>
      </div>

      <!-- Thống kê hồ sơ thanh toán ĐÃ TRẢ LẠI NHÀ THẦU & YÊU CẦU LÀM LẠI -->
      <div class="office-card" style="padding:10px 14px; background:rgba(244, 63, 94, 0.07); border:1px solid rgba(244, 63, 94, 0.28); display:flex; flex-direction:column; gap:8px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px;">
          <div style="font-size:0.82rem; font-weight:700; color:#f43f5e;">
            <i class="fa-solid fa-rotate-left"></i> Hồ sơ thanh toán đã trả lại nhà thầu &amp; yêu cầu làm lại (Nhóm B):
          </div>
          <div style="display:flex; flex-wrap:wrap; gap:6px; font-size:0.78rem; align-items:center;">
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(244,63,94,0.4); color:#f43f5e;">Đã trả lại: <strong>${summary.returnedPaymentCount}</strong></span>
            <span class="badge" style="background:var(--bg-card); border:1px solid rgba(249,115,22,0.4); color:#f97316;">Yêu cầu làm lại (YC sửa): <strong>${summary.revisionPaymentCount}</strong></span>
            ${(summary.returnedPaymentLabels.length || summary.revisionPaymentLabels.length) ? `<button type="button" class="button button-outline button-sm btn-qs-copy-list" data-copy-text="${esc([summary.returnedPaymentLabels.length ? `Trả lại: ${summary.returnedPaymentLabels.join('; ')}` : '', summary.revisionPaymentLabels.length ? `YC làm lại: ${summary.revisionPaymentLabels.join('; ')}` : ''].filter(Boolean).join(' | '))}" style="padding:2px 8px; font-size:0.74rem;" title="Copy danh sách Trả lại / Yêu cầu làm lại"><i class="fa-regular fa-copy"></i> Copy</button>` : ''}
          </div>
        </div>
        <div style="display:grid; grid-template-columns:repeat(auto-fit, minmax(280px, 1fr)); gap:8px; font-size:0.8rem; color:var(--text-main);">
          <div style="background:var(--bg-card-subtle); padding:6px 10px; border-radius:6px; border:1px dashed rgba(244,63,94,0.35); line-height:1.45;">
            <strong style="color:#f43f5e;">Đã trả lại (${summary.returnedPaymentCount} bộ):</strong>
            ${summary.returnedPaymentLabels.length ? esc(summary.returnedPaymentLabels.join('; ')) : '<span style="color:var(--text-muted);">Không có</span>'}
          </div>
          <div style="background:var(--bg-card-subtle); padding:6px 10px; border-radius:6px; border:1px dashed rgba(249,115,22,0.35); line-height:1.45;">
            <strong style="color:#f97316;">Yêu cầu làm lại (${summary.revisionPaymentCount} bộ):</strong>
            ${summary.revisionPaymentLabels.length ? esc(summary.revisionPaymentLabels.join('; ')) : '<span style="color:var(--text-muted);">Không có</span>'}
          </div>
        </div>
      </div>

      <!-- Tổng hợp theo từng tuần trong kỳ -->
      <div class="office-card" style="padding:12px 14px;">
        <div style="font-weight:700; font-size:0.86rem; margin-bottom:8px; color:var(--primary);">
          <i class="fa-solid fa-calendar-week"></i> Tổng hợp số lượng hồ sơ theo Tuần (${esc(periodTitle)})
        </div>
        <div class="att-table-wrap">
          <table class="kpi-table">
            <thead>
              <tr>
                <th rowspan="2" style="vertical-align:middle; min-width:110px;">Tuần</th>
                <th colspan="5" style="text-align:center; background:rgba(37,99,235,0.08); color:#1d4ed8;">HS TT với CĐT (Nhóm A)</th>
                <th colspan="5" style="text-align:center; background:rgba(8,145,178,0.08); color:#0e7490;">HS TT Nhà thầu phụ (Nhóm B)</th>
                <th colspan="5" style="text-align:center; background:rgba(217,119,6,0.08); color:#b45309;">Hồ sơ khác</th>
                <th colspan="5" style="text-align:center; background:rgba(5,150,105,0.08); color:#047857;">Tổng cộng</th>
              </tr>
              <tr>
                <th style="text-align:center; font-size:0.71rem;" title="Lũy kế kỳ trước chưa hoàn thành">Lũy kế</th>
                <th style="text-align:center; font-size:0.71rem;">Tiếp nhận</th>
                <th style="text-align:center; font-size:0.71rem; background:rgba(16,185,129,0.14); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">Hoàn thành</th>
                <th style="text-align:center; font-size:0.71rem;">Trả lại</th>
                <th style="text-align:center; font-size:0.71rem;">Còn lại</th>
                <th style="text-align:center; font-size:0.71rem;" title="Lũy kế kỳ trước chưa hoàn thành">Lũy kế</th>
                <th style="text-align:center; font-size:0.71rem;">Tiếp nhận</th>
                <th style="text-align:center; font-size:0.71rem; background:rgba(16,185,129,0.14); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">Hoàn thành</th>
                <th style="text-align:center; font-size:0.71rem;">Trả lại</th>
                <th style="text-align:center; font-size:0.71rem;">Còn lại</th>
                <th style="text-align:center; font-size:0.71rem;" title="Lũy kế kỳ trước chưa hoàn thành">Lũy kế</th>
                <th style="text-align:center; font-size:0.71rem;">Tiếp nhận</th>
                <th style="text-align:center; font-size:0.71rem; background:rgba(16,185,129,0.14); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">Hoàn thành</th>
                <th style="text-align:center; font-size:0.71rem;">Trả lại</th>
                <th style="text-align:center; font-size:0.71rem;">Còn lại</th>
                <th style="text-align:center; font-size:0.71rem;" title="Lũy kế kỳ trước chưa hoàn thành">Lũy kế</th>
                <th style="text-align:center; font-size:0.71rem;">Tiếp nhận</th>
                <th style="text-align:center; font-size:0.71rem; background:rgba(16,185,129,0.14); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">Hoàn thành</th>
                <th style="text-align:center; font-size:0.71rem;">Trả lại</th>
                <th style="text-align:center; font-size:0.71rem;">Còn lại</th>
              </tr>
            </thead>
            <tbody>
              ${weekBuckets.map((wb) => `
                <tr>
                  <td><strong>${esc(wb.label)}</strong></td>
                  <td style="text-align:center; color:#94a3b8;">${wb.cdtStats.carriedOver}</td>
                  <td style="text-align:center; color:#0ea5e9; font-weight:600;">${wb.cdtStats.received}</td>
                  <td style="text-align:center; background:rgba(16,185,129,0.08); color:#059669; font-weight:700; border-left:1px solid rgba(16,185,129,0.18); border-right:1px solid rgba(16,185,129,0.18);">${wb.cdtStats.completed}</td>
                  <td style="text-align:center; color:#ef4444; font-weight:600;">${wb.cdtStats.returned}</td>
                  <td style="text-align:center; color:#f59e0b;">${wb.cdtStats.remaining}</td>
                  <td style="text-align:center; color:#94a3b8;">${wb.ntpStats.carriedOver}</td>
                  <td style="text-align:center; color:#0ea5e9; font-weight:600;">${wb.ntpStats.received}</td>
                  <td style="text-align:center; background:rgba(16,185,129,0.08); color:#059669; font-weight:700; border-left:1px solid rgba(16,185,129,0.18); border-right:1px solid rgba(16,185,129,0.18);">${wb.ntpStats.completed}</td>
                  <td style="text-align:center; color:#ef4444; font-weight:600;">${wb.ntpStats.returned}</td>
                  <td style="text-align:center; color:#f59e0b;">${wb.ntpStats.remaining}</td>
                  <td style="text-align:center; color:#94a3b8;">${wb.otherStats.carriedOver}</td>
                  <td style="text-align:center; color:#0ea5e9; font-weight:600;">${wb.otherStats.received}</td>
                  <td style="text-align:center; background:rgba(16,185,129,0.08); color:#059669; font-weight:700; border-left:1px solid rgba(16,185,129,0.18); border-right:1px solid rgba(16,185,129,0.18);">${wb.otherStats.completed}</td>
                  <td style="text-align:center; color:#ef4444; font-weight:600;">${wb.otherStats.returned}</td>
                  <td style="text-align:center; color:#f59e0b;">${wb.otherStats.remaining}</td>
                  <td style="text-align:center; color:#94a3b8; font-weight:700;">${wb.totalStats.carriedOver}</td>
                  <td style="text-align:center; color:#0ea5e9; font-weight:700;">${wb.totalStats.received}</td>
                  <td style="text-align:center; background:rgba(16,185,129,0.12); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.24); border-right:1px solid rgba(16,185,129,0.24);">${wb.totalStats.completed}</td>
                  <td style="text-align:center; color:#ef4444; font-weight:700;">${wb.totalStats.returned}</td>
                  <td style="text-align:center; color:#f59e0b; font-weight:700;">${wb.totalStats.remaining}</td>
                </tr>
              `).join('')}
              <tr style="background:var(--bg-card-subtle); font-weight:800;">
                <td>Tổng cả kỳ (${esc(periodTitle)})</td>
                <td style="text-align:center; color:#94a3b8;">${summary.cdtStats.carriedOver}</td>
                <td style="text-align:center; color:#0ea5e9;">${summary.cdtStats.received}</td>
                <td style="text-align:center; background:rgba(16,185,129,0.16); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">${summary.cdtStats.completed}</td>
                <td style="text-align:center; color:#ef4444;">${summary.cdtStats.returned}</td>
                <td style="text-align:center; color:#f59e0b;">${summary.cdtStats.remaining}</td>
                <td style="text-align:center; color:#94a3b8;">${summary.ntpStats.carriedOver}</td>
                <td style="text-align:center; color:#0ea5e9;">${summary.ntpStats.received}</td>
                <td style="text-align:center; background:rgba(16,185,129,0.16); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">${summary.ntpStats.completed}</td>
                <td style="text-align:center; color:#ef4444;">${summary.ntpStats.returned}</td>
                <td style="text-align:center; color:#f59e0b;">${summary.ntpStats.remaining}</td>
                <td style="text-align:center; color:#94a3b8;">${summary.otherStats.carriedOver}</td>
                <td style="text-align:center; color:#0ea5e9;">${summary.otherStats.received}</td>
                <td style="text-align:center; background:rgba(16,185,129,0.16); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.28); border-right:1px solid rgba(16,185,129,0.28);">${summary.otherStats.completed}</td>
                <td style="text-align:center; color:#ef4444;">${summary.otherStats.returned}</td>
                <td style="text-align:center; color:#f59e0b;">${summary.otherStats.remaining}</td>
                <td style="text-align:center; color:#94a3b8;">${summary.totalStats.carriedOver}</td>
                <td style="text-align:center; color:#0ea5e9;">${summary.totalStats.received}</td>
                <td style="text-align:center; background:rgba(16,185,129,0.18); color:#047857; font-weight:800; border-left:1px solid rgba(16,185,129,0.32); border-right:1px solid rgba(16,185,129,0.32);">${summary.totalStats.completed}</td>
                <td style="text-align:center; color:#ef4444;">${summary.totalStats.returned}</td>
                <td style="text-align:center; color:#f59e0b;">${summary.totalStats.remaining}</td>
              </tr>
            </tbody>
          </table>
        </div>
      </div>

      <!-- Nhật ký chi tiết từng ngày -->
      <div class="office-card" style="padding:12px 14px;">
        <div style="display:flex; flex-wrap:wrap; justify-content:space-between; align-items:center; gap:8px; margin-bottom:8px;">
          <div style="font-weight:700; font-size:0.86rem; color:var(--primary);">
            <i class="fa-solid fa-clock-rotate-left"></i> Nhật ký xử lý hồ sơ chi tiết (${filteredRows.length} hồ sơ)
          </div>
          <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center;">
            <div style="display:inline-flex; flex-wrap:wrap; background:var(--bg-card-subtle); padding:3px; border-radius:8px; border:1px solid var(--border-color); gap:4px;">
              <button type="button" class="button button-sm ${st.groupFilter === 'all' ? 'button-primary' : 'button-outline'}" data-qs-grp="all" style="border:none;">Tất cả (${summary.rowCounts.all})</button>
              <button type="button" class="button button-sm ${st.groupFilter === 'cdt_ipc' ? 'button-primary' : 'button-outline'}" data-qs-grp="cdt_ipc" style="border:none;">HS TT nhóm A (${summary.rowCounts.cdt_ipc})</button>
              <button type="button" class="button button-sm ${st.groupFilter === 'ntp_check' ? 'button-primary' : 'button-outline'}" data-qs-grp="ntp_check" style="border:none;">HS TT nhóm B (${summary.rowCounts.ntp_check})</button>
              <button type="button" class="button button-sm ${st.groupFilter === 'other_doc' ? 'button-primary' : 'button-outline'}" data-qs-grp="other_doc" style="border:none;">HS khác (${summary.rowCounts.other_doc})</button>
            </div>
            <input type="text" id="inp-qs-search" value="${esc(st.search)}" placeholder="Tìm mã HS, đối tác..." style="padding:4px 8px; border:1px solid var(--border-color); border-radius:6px; font-size:0.78rem; width:190px;">
          </div>
        </div>
        <div class="att-table-wrap" style="max-height:420px; overflow:auto;">
          <table class="kpi-table">
            <thead>
              <tr>
                <th style="width:92px;">Ngày</th>
                <th style="width:165px;">Nhóm KPI</th>
                <th style="width:165px;">Mã HS / Số HĐ</th>
                <th>Đối tác / Đơn vị</th>
                <th>Nội dung công việc đã làm</th>
                <th style="width:128px; text-align:center;">Trạng thái</th>
                <th>Ghi chú</th>
                <th style="width:54px;">Mở</th>
              </tr>
            </thead>
            <tbody>
              ${filteredRows.length === 0
                ? `<tr><td colspan="8" style="text-align:center; padding:18px; color:var(--text-muted);">Chưa có nhật ký xử lý hồ sơ nào trong kỳ ${esc(periodTitle)}.</td></tr>`
                : filteredRows.map((ev) => `
                  <tr>
                    <td style="text-align:center;">
                      <strong>${esc(fmtVN(ev.date))}</strong>
                      ${ev.isCarriedOver ? `<div style="font-size:0.66rem; color:#64748b; font-weight:600;">Lũy kế kỳ trước</div>` : ''}
                      ${ev.time ? `<div style="font-size:0.7rem; color:var(--text-muted);">${esc(ev.time)}</div>` : ''}
                      ${ev.softDate ? `<div style="font-size:0.68rem; color:#0284c7;">Mềm: ${esc(fmtShortVN(ev.softDate))}</div>` : ''}
                      ${ev.hardDate
                        ? `<div style="font-size:0.68rem; color:#7c3aed;">Cứng: ${esc(fmtShortVN(ev.hardDate))}</div>`
                        : (ev.actualReceiveDate ? `<div style="font-size:0.68rem; color:var(--text-muted);">TN: ${esc(fmtShortVN(ev.actualReceiveDate))}</div>` : '')}
                      ${ev.isCompleted && ev.doneDate ? `<div style="font-size:0.68rem; color:#047857;">HT: ${esc(fmtShortVN(ev.doneDate))}</div>` : ''}
                    </td>
                    <td><span style="font-size:0.75rem; font-weight:600;">${esc(ev.kpiLabel)}</span></td>
                    <td><strong>${esc(ev.docCode)}</strong>${ev.contractNo ? `<div style="font-size:0.7rem; color:var(--text-muted);">${esc(ev.contractNo)}</div>` : ''}</td>
                    <td>${esc(ev.partner || '—')}</td>
                    <td>${esc(ev.action)}</td>
                    <td style="text-align:center;">
                      ${ev.isReturnedDoc
                        ? `<span class="badge" style="background:rgba(225,29,72,0.1); color:#be123c; border:1px solid rgba(225,29,72,0.3);">Đã trả lại</span>`
                        : ev.isCompleted
                          ? `<span class="badge" style="background:rgba(5,150,105,0.12); color:#047857; border:1px solid rgba(5,150,105,0.3);">Đã hoàn thành</span>`
                          : ev.isRevisionDoc
                            ? `<span class="badge" style="background:rgba(234,88,12,0.1); color:#c2410c; border:1px solid rgba(234,88,12,0.3);">YC làm lại / Đang XL</span>`
                            : `<span class="badge" style="background:rgba(37,99,235,0.1); color:#1d4ed8; border:1px solid rgba(37,99,235,0.28);">Tiếp nhận / Đang XL</span>`}
                      ${ev.processingDays !== null
                        ? `<div style="font-size:0.7rem; margin-top:3px; font-weight:600; color:${ev.isCompleted ? '#047857' : '#d97706'};">${ev.isCompleted ? `XL: ${ev.processingDays} ngày` : `Đang XL: ${ev.processingDays} ngày`}</div>`
                        : ''}
                    </td>
                    <td style="white-space:pre-line; font-size:0.78rem;">${esc(ev.note || '')}</td>
                    <td style="text-align:center;">
                      ${ev.isManual
                        ? `<button type="button" class="button button-outline button-sm btn-qs-del-manual" data-mid="${esc(ev.manualId || ev.id)}" style="padding:2px 6px; color:#dc2626;" title="Xóa dòng ghi tay"><i class="fa-solid fa-trash-can"></i></button>`
                        : ev.docId
                          ? `<button type="button" class="button button-outline button-sm btn-qs-open-doc" data-doc-id="${esc(ev.docId)}" style="padding:2px 7px;" title="Mở hồ sơ ở Reminder"><i class="fa-solid fa-arrow-up-right-from-square"></i></button>`
                          : ''}
                    </td>
                  </tr>
                `).join('')}
            </tbody>
          </table>
        </div>
      </div>
    </div>
  `;

  const rerender = () => renderQsWorkLogTab(mgr, container);

  container.querySelectorAll('[data-qs-pmode]').forEach((btn) => {
    btn.addEventListener('click', () => {
      st.periodMode = btn.getAttribute('data-qs-pmode');
      rerender();
    });
  });

  container.querySelector('#inp-qs-week')?.addEventListener('change', (e) => {
    st.weekStart = getMondayIso(e.target.value);
    rerender();
  });
  container.querySelector('#inp-qs-month')?.addEventListener('change', (e) => {
    st.month = e.target.value || todayIso().slice(0, 7);
    rerender();
  });
  container.querySelector('#inp-qs-from')?.addEventListener('change', (e) => {
    st.fromDate = e.target.value;
    rerender();
  });
  container.querySelector('#inp-qs-to')?.addEventListener('change', (e) => {
    st.toDate = e.target.value;
    rerender();
  });

  container.querySelector('#btn-qs-prev-period')?.addEventListener('click', () => {
    if (st.periodMode === 'week') {
      st.weekStart = addDaysIso(st.weekStart, -7);
    } else if (st.periodMode === 'month') {
      const [y, m] = st.month.split('-').map(Number);
      const d = new Date(y, m - 2, 1);
      st.month = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
    }
    rerender();
  });
  container.querySelector('#btn-qs-next-period')?.addEventListener('click', () => {
    if (st.periodMode === 'week') {
      st.weekStart = addDaysIso(st.weekStart, 7);
    } else if (st.periodMode === 'month') {
      const [y, m] = st.month.split('-').map(Number);
      const d = new Date(y, m, 1);
      st.month = `${d.getFullYear()}-${pad2(d.getMonth() + 1)}`;
    }
    rerender();
  });

  container.querySelectorAll('[data-qs-grp]').forEach((btn) => {
    btn.addEventListener('click', () => {
      st.groupFilter = btn.getAttribute('data-qs-grp') || 'all';
      rerender();
    });
  });
  container.querySelectorAll('.btn-qs-copy-list').forEach((btn) => {
    btn.addEventListener('click', async () => {
      const txt = btn.getAttribute('data-copy-text') || '';
      if (!txt) return;
      try {
        await navigator.clipboard.writeText(txt);
        mgr.showToast?.('Đã copy danh sách hồ sơ hoàn thành!', 'success');
      } catch (_) {
        mgr.showToast?.('Không thể copy tự động, vui lòng bôi đen văn bản.', 'warning');
      }
    });
  });

  container.querySelector('#inp-qs-search')?.addEventListener('input', (e) => {
    st.search = e.target.value;
    rerender();
  });

  container.querySelectorAll('.btn-qs-open-doc').forEach((btn) => {
    btn.addEventListener('click', () => {
      const docId = btn.getAttribute('data-doc-id');
      if (docId && window.app?.openReminderForDoc) {
        window.app.openReminderForDoc(docId);
      } else if (docId) {
        mgr.selectedReminderDocId = docId;
        window.app?.switchCpmsTab?.('reminder');
      }
    });
  });

  container.querySelectorAll('.btn-qs-del-manual').forEach((btn) => {
    btn.addEventListener('click', () => {
      const mid = btn.getAttribute('data-mid');
      saveManualLogs(loadManualLogs().filter((x) => x.id !== mid));
      rerender();
    });
  });

  container.querySelector('#btn-qs-add-manual')?.addEventListener('click', () => {
    const modal = document.createElement('div');
    modal.className = 'modal-overlay';
    modal.style.zIndex = '11500';
    modal.innerHTML = `
      <div class="modal-content" style="max-width:460px; width:95%; padding:16px; background:#fff; color:#0f172a; border-radius:10px;">
        <h3 style="margin:0 0 12px 0; font-size:1rem;">Ghi nhật ký công việc QS</h3>
        <div style="display:flex; flex-direction:column; gap:8px; font-size:0.84rem;">
          <label>Ngày thực hiện<input type="date" id="qs-m-date" class="form-control" value="${esc(todayIso())}"></label>
          <label>Nhóm KPI
            <select id="qs-m-grp" class="form-control">
              <option value="other_doc">4. Hồ sơ khác (Phân bổ chi phí, Tiện ích, CV...)</option>
              <option value="cdt_ipc">1. Hồ sơ thanh toán với CĐT</option>
              <option value="ntp_check">2. Kiểm tra HS TT nhà thầu phụ</option>
              <option value="ntp_confirm">3. Xác nhận HS TT nhà thầu phụ</option>
            </select>
          </label>
          <label>Mã hồ sơ / Số hiệu<input type="text" id="qs-m-code" class="form-control" placeholder="VD: Phân bổ T12, CV-01..."></label>
          <label>Nội dung công việc<input type="text" id="qs-m-action" class="form-control" placeholder="VD: Lập bảng phân bổ chi phí tiện ích tháng 12"></label>
          <label>Ghi chú<textarea id="qs-m-note" rows="2" class="form-control"></textarea></label>
        </div>
        <div style="display:flex; justify-content:flex-end; gap:8px; margin-top:12px;">
          <button type="button" class="button button-outline button-sm" id="qs-m-cancel">Hủy</button>
          <button type="button" class="button button-primary button-sm" id="qs-m-save">Lưu nhật ký</button>
        </div>
      </div>
    `;
    document.body.appendChild(modal);
    modal.querySelector('#qs-m-cancel')?.addEventListener('click', () => modal.remove());
    modal.querySelector('#qs-m-save')?.addEventListener('click', () => {
      const grpSel = modal.querySelector('#qs-m-grp');
      const entry = {
        id: `manual-${Date.now()}`,
        date: modal.querySelector('#qs-m-date')?.value || todayIso(),
        kpiGroup: grpSel?.value || 'other_doc',
        kpiLabel: grpSel?.options?.[grpSel.selectedIndex]?.text || 'Hồ sơ khác',
        docCode: modal.querySelector('#qs-m-code')?.value || 'Ghi tay',
        action: modal.querySelector('#qs-m-action')?.value || 'Xử lý hồ sơ',
        note: modal.querySelector('#qs-m-note')?.value || '',
      };
      const list = loadManualLogs();
      list.push(entry);
      saveManualLogs(list);
      modal.remove();
      rerender();
    });
  });

  container.querySelector('#btn-qs-sync-kpi')?.addEventListener('click', () => {
    const offMgr = window.officeManager;
    if (!offMgr?.data?.kpiV2) {
      mgr.showToast?.('Vui lòng mở mục Văn phòng -> KPI Mẫu 2027 ít nhất 1 lần trước khi đồng bộ.', 'warning');
      return;
    }
    const ym = st.periodMode === 'month' ? st.month : rangeFrom.slice(0, 7);
    const periodObj = offMgr.data.kpiV2.monthPeriods?.[ym];
    if (!periodObj) {
      mgr.showToast?.(`Chưa tạo kỳ KPI Tháng ${ym} ở mục Văn phòng -> KPI Mẫu 2027.`, 'warning');
      return;
    }
    const emps = offMgr.getEmployeesForMonth(ym);
    const qsEmp = emps.find((e) => normStr(e.role).includes('qs')) || emps[0];
    if (!qsEmp || !periodObj.personalForms?.[qsEmp.id]) {
      mgr.showToast?.('Không tìm thấy phiếu KPI của cán bộ QS trong kỳ này.', 'warning');
      return;
    }
    const form = periodObj.personalForms[qsEmp.id];
    let updated = 0;
    (form.items || []).forEach((it) => {
      const t = normStr(it.title);
      if (t.includes('thanh toan') && t.includes('cdt')) { it.actual = summary.cdtIpc; updated++; }
      else if (t.includes('kiem tra') && t.includes('nha thau phu')) { it.actual = summary.ntpCheck; updated++; }
      else if (t.includes('xac nhan') && t.includes('nha thau phu')) { it.actual = summary.ntpConfirm; updated++; }
      else if (t.includes('ho so khac')) { it.actual = summary.otherDoc; updated++; }
    });
    form.submitted = true;
    offMgr.saveLocal();
    mgr.showToast?.(`Đã cập nhật ${updated} chỉ tiêu KPI từ Nhật ký QS vào phiếu của ${qsEmp.name} (Tháng ${ym})!`, 'success');
  });

  container.querySelector('#btn-qs-export-xlsx')?.addEventListener('click', async () => {
    if (!window.ExcelJS) {
      mgr.showToast?.('Thư viện ExcelJS chưa sẵn sàng.', 'error');
      return;
    }
    const wb = new window.ExcelJS.Workbook();
    const thin = { style: 'thin', color: { argb: 'FF334155' } };
    const borderAll = { top: thin, left: thin, bottom: thin, right: thin };
    const fillHdr = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FFDEEBF7' } };

    const ws1 = wb.addWorksheet('Tổng hợp Tuần & Tháng');
    ws1.columns = [{ width: 20 }, ...Array.from({ length: 20 }, () => ({ width: 10 }))];
    ws1.mergeCells('A1:U1');
    ws1.getCell('A1').value = `TỔNG HỢP NHẬT KÝ HỒ SƠ QS (${periodTitle})`;
    ws1.getCell('A1').font = { name: 'Times New Roman', size: 12, bold: true };
    ws1.getCell('A1').alignment = { horizontal: 'center' };
    ws1.getRow(1).height = 24;
    const rH0 = ws1.addRow(['Tuần', 'HS TT với CĐT (Nhóm A)', '', '', '', '', 'HS TT Nhà thầu phụ (Nhóm B)', '', '', '', '', 'Hồ sơ khác', '', '', '', '', 'Tổng cộng', '', '', '', '']);
    const rH1 = ws1.addRow(['', 'Lũy kế', 'Tiếp nhận', 'Hoàn thành', 'Trả lại', 'Còn lại', 'Lũy kế', 'Tiếp nhận', 'Hoàn thành', 'Trả lại', 'Còn lại', 'Lũy kế', 'Tiếp nhận', 'Hoàn thành', 'Trả lại', 'Còn lại', 'Lũy kế', 'Tiếp nhận', 'Hoàn thành', 'Trả lại', 'Còn lại']);
    ws1.mergeCells(`A${rH0.number}:A${rH1.number}`);
    ws1.mergeCells(`B${rH0.number}:F${rH0.number}`);
    ws1.mergeCells(`G${rH0.number}:K${rH0.number}`);
    ws1.mergeCells(`L${rH0.number}:P${rH0.number}`);
    ws1.mergeCells(`Q${rH0.number}:U${rH0.number}`);
    rH0.height = 22;
    rH1.height = 22;
    rH0.eachCell((c) => { c.fill = fillHdr; c.border = borderAll; c.font = { name: 'Times New Roman', size: 10, bold: true }; c.alignment = { horizontal: 'center', vertical: 'middle' }; });
    rH1.eachCell((c) => { c.fill = fillHdr; c.border = borderAll; c.font = { name: 'Times New Roman', size: 9, bold: true }; c.alignment = { horizontal: 'center', vertical: 'middle', wrapText: true }; });
    weekBuckets.forEach((wbk) => {
      const r = ws1.addRow([
        wbk.label,
        wbk.cdtStats.carriedOver, wbk.cdtStats.received, wbk.cdtStats.completed, wbk.cdtStats.returned, wbk.cdtStats.remaining,
        wbk.ntpStats.carriedOver, wbk.ntpStats.received, wbk.ntpStats.completed, wbk.ntpStats.returned, wbk.ntpStats.remaining,
        wbk.otherStats.carriedOver, wbk.otherStats.received, wbk.otherStats.completed, wbk.otherStats.returned, wbk.otherStats.remaining,
        wbk.totalStats.carriedOver, wbk.totalStats.received, wbk.totalStats.completed, wbk.totalStats.returned, wbk.totalStats.remaining,
      ]);
      r.eachCell((c, col) => { c.border = borderAll; c.font = { name: 'Times New Roman', size: 10 }; c.alignment = { horizontal: col === 1 ? 'left' : 'center' }; });
    });
    const rTot = ws1.addRow([
      `Tổng (${periodTitle})`,
      summary.cdtStats.carriedOver, summary.cdtStats.received, summary.cdtStats.completed, summary.cdtStats.returned, summary.cdtStats.remaining,
      summary.ntpStats.carriedOver, summary.ntpStats.received, summary.ntpStats.completed, summary.ntpStats.returned, summary.ntpStats.remaining,
      summary.otherStats.carriedOver, summary.otherStats.received, summary.otherStats.completed, summary.otherStats.returned, summary.otherStats.remaining,
      summary.totalStats.carriedOver, summary.totalStats.received, summary.totalStats.completed, summary.totalStats.returned, summary.totalStats.remaining,
    ]);
    rTot.eachCell((c, col) => { c.fill = fillHdr; c.border = borderAll; c.font = { name: 'Times New Roman', size: 10, bold: true }; c.alignment = { horizontal: col === 1 ? 'left' : 'center' }; });
    ws1.addRow([]);
    const setMergedWrapRowHeight = (row, text, totalWidth = 220) => {
      const usableCharsPerLine = Math.max(40, Math.floor(totalWidth * 0.85));
      const lines = String(text || '').split(/\r?\n/).reduce((sum, part) => {
        return sum + Math.max(1, Math.ceil(part.length / usableCharsPerLine));
      }, 0);
      row.height = Math.max(20, lines * 16 + 6);
    };
    const addMergedSummaryRow = (text) => {
      const r = ws1.addRow([text]);
      ws1.mergeCells(`A${r.number}:U${r.number}`);
      r.getCell(1).font = { name: 'Times New Roman', size: 10, bold: true };
      r.getCell(1).alignment = { wrapText: true, vertical: 'middle' };
      setMergedWrapRowHeight(r, text);
      return r;
    };
    addMergedSummaryRow(`HS TT đã hoàn thành với CĐT (Nhóm A - ${summary.cdtDoneByType.total} bộ): ${summary.cdtDoneLabels.join('; ') || 'Không có'}`);
    addMergedSummaryRow(`HS TT đã hoàn thành với NTP (Nhóm B - ${summary.ntpDoneCount} bộ): ${summary.ntpDoneLabels.join('; ') || 'Không có'}`);
    addMergedSummaryRow(`HS phát sinh (VO) đã hoàn thành (${summary.voDoneByGroup.total} bộ - Nhóm A: ${summary.voDoneByGroup.A} | Nhóm B: ${summary.voDoneByGroup.B}): ${summary.voDoneLabels.join('; ') || 'Không có'}`);
    addMergedSummaryRow(`HS thanh toán đã trả lại nhà thầu (${summary.returnedPaymentCount} bộ): ${summary.returnedPaymentLabels.join('; ') || 'Không có'} | Yêu cầu làm lại (${summary.revisionPaymentCount} bộ): ${summary.revisionPaymentLabels.join('; ') || 'Không có'}`);

    const ws2 = wb.addWorksheet('Nhật ký chi tiết');
    ws2.columns = [{ width: 13 }, { width: 13 }, { width: 15 }, { width: 13 }, { width: 14 }, { width: 24 }, { width: 22 }, { width: 26 }, { width: 32 }, { width: 18 }, { width: 24 }];
    const rH2 = ws2.addRow(['Ngày mới nhất', 'Nhận file mềm', 'Nhận bản cứng / Mặc định', 'Hoàn thành', 'Thời gian XL (ngày)', 'Nhóm KPI', 'Mã HS / Số HĐ', 'Đối tác', 'Nội dung công việc', 'Trạng thái', 'Ghi chú']);
    rH2.eachCell((c) => { c.fill = fillHdr; c.border = borderAll; c.font = { name: 'Times New Roman', size: 10, bold: true }; c.alignment = { horizontal: 'center', wrapText: true }; });
    filteredRows.forEach((ev) => {
      const stTxt = ev.isCompleted ? 'Đã hoàn thành' : 'Còn lại / Đang XL';
      const r = ws2.addRow([
        fmtVN(ev.date),
        ev.softDate ? fmtVN(ev.softDate) : '',
        ev.actualReceiveDate ? fmtVN(ev.actualReceiveDate) : '',
        ev.doneDate ? fmtVN(ev.doneDate) : '',
        ev.processingDays !== null ? ev.processingDays : '',
        ev.kpiLabel,
        ev.docCode,
        ev.partner,
        ev.action,
        stTxt,
        ev.note,
      ]);
      r.eachCell((c, col) => { c.border = borderAll; c.font = { name: 'Times New Roman', size: 10 }; c.alignment = { horizontal: (col <= 5 || col === 10) ? 'center' : 'left', wrapText: true }; });
    });

    const buf = await wb.xlsx.writeBuffer();
    const blob = new Blob([buf], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url;
    a.download = `Nhat_ky_QS_${rangeFrom}_${rangeTo}.xlsx`;
    a.click();
    setTimeout(() => URL.revokeObjectURL(url), 1000);
  });
}
