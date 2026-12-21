/**
 * MAIO — VBA HSCL: Tiến độ (MS Project) & Danh mục Hồ sơ (DMHS) tự động liên kết
 * Hỗ trợ:
 *  - Auto-Scheduling theo Predecessors (FS, SS, FF, +/- ngày, nhiều phụ thuộc)
 *  - Summary Tasks (nhóm cha thu gọn/mở rộng + thanh Gantt đen 2 móc)
 *  - Critical Path (đường găng màu đỏ) & SVG đường nối phụ thuộc
 *  - Kéo thả (Drag & Drop) sắp xếp thứ tự công việc & tự động remap STT phụ thuộc
 *  - Xuất file Tiến độ Project Excel (.xlsx) có tô màu Gantt theo ngày bằng ExcelJS
 */

import { SAMPLE_VBA_SCHEDULE_ROWS } from './hscl-defaults.js?v=1.1';

function esc(str) {
  return String(str ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function toRoman(num) {
  const n = Math.max(1, Math.floor(Number(num) || 1));
  const map = [
    [1000, 'M'], [900, 'CM'], [500, 'D'], [400, 'CD'],
    [100, 'C'], [90, 'XC'], [50, 'L'], [40, 'XL'],
    [10, 'X'], [9, 'IX'], [5, 'V'], [4, 'IV'], [1, 'I'],
  ];
  let rem = n;
  let out = '';
  for (const [val, sym] of map) {
    while (rem >= val) { out += sym; rem -= val; }
  }
  return out;
}

const TCVN3_MAP = {
  '¡': 'Ă', '¢': 'Â', '£': 'Ê', '¤': 'Ô', '¥': 'Ơ', '¦': 'Ư', '§': 'Đ',
  '¨': 'ă', '©': 'â', 'ª': 'ê', '«': 'ô', '¬': 'ơ', '\u00AD': 'ư', '®': 'đ',
  'µ': 'à', '¶': 'ả', '·': 'ã', '¸': 'á', '¹': 'ạ',
  '»': 'ằ', '¼': 'ẳ', '½': 'ẵ', '¾': 'ắ', 'Æ': 'ặ',
  'Ç': 'ầ', 'È': 'ẩ', 'É': 'ẫ', 'Ê': 'ấ', 'Ë': 'ậ',
  'Ì': 'è', 'Î': 'ẻ', 'Ï': 'ẽ', 'Ð': 'é', 'Ñ': 'ẹ',
  'Ò': 'ề', 'Ó': 'ể', 'Ô': 'ễ', 'Õ': 'ế', 'Ö': 'ệ',
  '×': 'ì', 'Ø': 'ỉ', 'Ü': 'ĩ', 'Ý': 'í', 'Þ': 'ị',
  'ß': 'ò', 'á': 'ỏ', 'â': 'õ', 'ä': 'ọ',
  'å': 'ồ', 'æ': 'ổ', 'ç': 'ỗ', 'è': 'ố', 'é': 'ộ',
  'ê': 'ờ', 'ë': 'ở', 'ì': 'ỡ', 'í': 'ớ', 'î': 'ợ',
  'ï': 'ù', 'ñ': 'ủ', 'ò': 'ũ', 'ó': 'ú', 'ô': 'ụ',
  'õ': 'ừ', 'ö': 'ử', '÷': 'ữ', 'ø': 'ứ', 'ù': 'ự',
  'ú': 'ỳ', 'û': 'ỷ', 'ü': 'ỹ', 'ý': 'ý', 'þ': 'ỵ',
};

const TCVN3_SIGNAL_RE = /[¡¢£¤¥¦§¨©ª«¬®µ¶·¸¹»¼½¾ÆÇÈÉÊËÌÎÏÐÑÒÓÔÕÖ×ØÜÞßäåæçëîïñö÷øûüþ]/;

function fixVietnameseFont(str) {
  const s = String(str ?? '');
  if (!s) return '';
  // Nếu đã có ký tự Unicode tiếng Việt (> \u0100 ngoài trừ ký tự đặc biệt) thì giữ nguyên
  if (/[\u0102\u0103\u0110\u0111\u01A0\u01A1\u01AF\u01B0\u1EA0-\u1EF9]/.test(s)) return s;
  if (!TCVN3_SIGNAL_RE.test(s)) return s;
  return Array.from(s).map((ch) => TCVN3_MAP[ch] || ch).join('');
}

function decodeProjectFileText(buf) {
  const bytes = new Uint8Array(buf);
  if (bytes.length >= 2 && bytes[0] === 0xFF && bytes[1] === 0xFE) {
    return new TextDecoder('utf-16le').decode(buf);
  }
  if (bytes.length >= 2 && bytes[0] === 0xFE && bytes[1] === 0xFF) {
    return new TextDecoder('utf-16be').decode(buf);
  }
  const utf8Text = new TextDecoder('utf-8', { fatal: false }).decode(buf);
  const decl = utf8Text.slice(0, 240).toLowerCase();
  if (decl.includes('encoding="windows-1258"') || decl.includes("encoding='windows-1258'")) {
    try { return new TextDecoder('windows-1258').decode(buf); } catch (_) { /* ignore */ }
  }
  if (utf8Text.includes('\uFFFD') || decl.includes('iso-8859-1') || decl.includes('windows-1252')) {
    try { return new TextDecoder('windows-1258').decode(buf); } catch (_) {
      try { return new TextDecoder('windows-1252').decode(buf); } catch (_) { /* ignore */ }
    }
  }
  return utf8Text;
}

function fmtDate(iso) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  return m ? `${m[3]}/${m[2]}/${m[1]}` : String(iso);
}

function addDays(iso, days) {
  if (!iso) return '';
  const m = String(iso).match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return '';
  const d = new Date(Date.UTC(Number(m[1]), Number(m[2]) - 1, Number(m[3]) + Number(days || 0)));
  return d.toISOString().slice(0, 10);
}

function diffDays(aIso, bIso) {
  const ma = String(aIso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  const mb = String(bIso || '').match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!ma || !mb) return 0;
  const a = Date.UTC(Number(ma[1]), Number(ma[2]) - 1, Number(ma[3]));
  const b = Date.UTC(Number(mb[1]), Number(mb[2]) - 1, Number(mb[3]));
  return Math.round((b - a) / 86400000);
}

function parsePredecessors(expr) {
  const raw = String(expr || '').trim();
  if (!raw) return [];
  return raw.split(/[,;]+/).map((part) => {
    const m = part.trim().toUpperCase().match(/^(\d+)\s*(FS|SS|FF)?\s*([+-]\s*\d+)?$/);
    if (!m) return null;
    return {
      stt: Number(m[1]),
      type: m[2] || 'FS',
      lag: m[3] ? Number(m[3].replace(/\s+/g, '')) : 0,
    };
  }).filter(Boolean);
}

/**
 * Tự động tính lịch MS Project (Forward Pass + Critical Path đơn giản)
 */
export function computeProjectSchedule(tasks) {
  const list = Array.isArray(tasks) ? tasks : [];
  const computed = list.map((t, idx) => {
    const days = Math.max(0, Number(t.days ?? 1));
    const start = t.startDate || new Date().toISOString().slice(0, 10);
    const end = days === 0 ? start : addDays(start, Math.max(0, days - 1));
    return { ...t, stt: idx + 1, days, startDate: start, endDate: end, deps: parsePredecessors(t.dep), isCritical: false };
  });

  // Forward pass (lặp tối đa 3 lần để lan truyền chuỗi phụ thuộc)
  for (let pass = 0; pass < 3; pass++) {
    computed.forEach((task) => {
      if (!task.deps.length) return;
      let maxReqStart = '';
      task.deps.forEach((d) => {
        if (d.stt === task.stt) return;
        const pred = computed[d.stt - 1];
        if (!pred) return;
        let candidateStart = '';
        if (d.type === 'FS') {
          candidateStart = addDays(pred.endDate, 1 + d.lag);
        } else if (d.type === 'SS') {
          candidateStart = addDays(pred.startDate, d.lag);
        } else if (d.type === 'FF') {
          const reqEnd = addDays(pred.endDate, d.lag);
          candidateStart = task.days === 0 ? reqEnd : addDays(reqEnd, -(Math.max(0, task.days - 1)));
        }
        if (candidateStart && (!maxReqStart || candidateStart > maxReqStart)) {
          maxReqStart = candidateStart;
        }
      });
      if (maxReqStart) {
        task.startDate = maxReqStart;
        task.endDate = task.days === 0 ? maxReqStart : addDays(maxReqStart, Math.max(0, task.days - 1));
      }
    });
  }

  // Đồng bộ ngược lại startDate/endDate vào mảng tasks gốc
  computed.forEach((c, i) => {
    if (list[i]) {
      list[i].startDate = c.startDate;
      list[i].endDate = c.endDate;
    }
  });

  // Xác định Critical Path (Backward trace từ task kết thúc muộn nhất)
  let maxProjectEnd = '';
  computed.forEach((c) => {
    if (c.endDate && (!maxProjectEnd || c.endDate > maxProjectEnd)) maxProjectEnd = c.endDate;
  });
  const criticalSet = new Set();
  computed.forEach((c) => {
    if (c.endDate === maxProjectEnd) criticalSet.add(c.stt);
  });
  for (let pass = 0; pass < computed.length; pass++) {
    let changed = false;
    computed.forEach((c) => {
      if (!criticalSet.has(c.stt)) return;
      c.deps.forEach((d) => {
        const pred = computed[d.stt - 1];
        if (!pred || criticalSet.has(pred.stt)) return;
        const expectedStart = d.type === 'FS'
          ? addDays(pred.endDate, 1 + d.lag)
          : d.type === 'SS'
            ? addDays(pred.startDate, d.lag)
            : c.startDate;
        if (diffDays(expectedStart, c.startDate) <= 0) {
          criticalSet.add(pred.stt);
          changed = true;
        }
      });
    });
    if (!changed) break;
  }
  computed.forEach((c) => {
    c.isCritical = criticalSet.has(c.stt);
  });

  return { computed, maxProjectEnd };
}

/**
 * Khi kéo thả đổi thứ tự dòng, tự động cập nhật lại STT trong cột Phụ thuộc theo ID công việc
 */
function remapPredecessorsAfterMove(tasks, oldOrderIds) {
  const newSttById = new Map();
  tasks.forEach((t, i) => newSttById.set(t.id, i + 1));

  tasks.forEach((t) => {
    const deps = parsePredecessors(t.dep);
    if (!deps.length) return;
    const updated = deps.map((d) => {
      const targetId = oldOrderIds[d.stt - 1];
      const nextStt = targetId ? newSttById.get(targetId) : null;
      if (!nextStt || nextStt === newSttById.get(t.id)) return null;
      const lagStr = d.lag > 0 ? `+${d.lag}` : d.lag < 0 ? String(d.lag) : '';
      return `${nextStt}${d.type}${lagStr}`;
    }).filter(Boolean);
    t.dep = updated.join(', ');
  });
}

export function getAllSchedules(mgr) {
  if (!Array.isArray(mgr.data.scheduleTasks)) mgr.data.scheduleTasks = [];
  if (!Array.isArray(mgr.data.standaloneSchedules)) mgr.data.standaloneSchedules = [];
  const mainSch = {
    isHscl: true,
    isPrimary: true,
    id: 'hscl',
    name: mgr.data.hsclScheduleName || 'Tiến độ tổng thể',
    description: mgr.data.hsclScheduleDesc || '',
    meta: null,
    tasks: mgr.data.scheduleTasks,
    setTasks: (arr) => { mgr.data.scheduleTasks = arr; },
    getPrintConfig: () => mgr.data.schedulePrintConfig,
    setPrintConfig: (c) => { mgr.data.schedulePrintConfig = c; },
  };
  const extraSchs = mgr.data.standaloneSchedules.map((found) => {
    if (!Array.isArray(found.tasks)) found.tasks = [];
    return {
      isHscl: true,
      isPrimary: false,
      id: found.id,
      name: found.name || 'Tiến độ thi công',
      description: found.description || '',
      meta: found,
      tasks: found.tasks,
      setTasks: (arr) => { found.tasks = arr; },
      getPrintConfig: () => found.printConfig,
      setPrintConfig: (c) => { found.printConfig = c; },
    };
  });
  return [mainSch, ...extraSchs];
}

/**
 * Tự động sinh toàn bộ Danh mục Hồ sơ (DMHS) từ tất cả các bảng Tiến độ (Project)
 */
export function syncDmhsFromSchedule(mgr) {
  const allSchedules = getAllSchedules(mgr);
  const existingDmhs = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const prevByTaskId = new Map(existingDmhs.map((r) => [r.taskId, r]));
  const nextDmhs = [];

  allSchedules.forEach((sch) => {
    const tasks = sch.tasks;
    computeProjectSchedule(tasks);
    const docCounters = new Map();
    const sectionGroupOrder = { A: new Map(), B: new Map() };

    tasks.forEach((t, idx) => {
      const sec = (t.section || 'B') === 'A' ? 'A' : 'B';
      const grpTitle = t.groupTitle || (sec === 'A' ? 'LẤY MẪU VL ĐẦU VÀO' : 'NGHIỆM THU CÔNG VIỆC');
      const secGrpMap = sectionGroupOrder[sec];
      if (!secGrpMap.has(grpTitle)) {
        secGrpMap.set(grpTitle, toRoman(secGrpMap.size + 1));
      }
      const autoGroupCode = secGrpMap.get(grpTitle);
      t.groupCode = autoGroupCode;

      const loc = String(t.locationCode || '').trim().toUpperCase();
      const counterKey = loc || (sec === 'A' ? '__A__' : '__B__');
      const count = (docCounters.get(counterKey) || 0) + 1;
      docCounters.set(counterKey, count);
      const autoNo = t.docNo ? String(t.docNo) : String(count).padStart(2, '0');
      const start = t.startDate || '';
      const days = Math.max(0, Number(t.days ?? 1));
      const end = t.endDate || (start ? addDays(start, Math.max(0, days - 1)) : '');
      const isMat = sec === 'A';
      const hasTest = Boolean(String(t.testContent || '').trim());

      const prev = prevByTaskId.get(t.id);
      const hasCustomMat = typeof t.hasMaterialSample === 'boolean' ? t.hasMaterialSample : (isMat || hasTest);
      const defaultSampleDate = hasCustomMat ? start : '';
      const resultOffset = loc === 'CP' ? 28 : 1;
      const defaultResultDate = hasCustomMat ? addDays(start, resultOffset) : '';
      const resolvedSampleDate = t.sampleDate || (prev?.manualDates ? prev.sampleDate : defaultSampleDate);
      const resolvedResultDate = t.resultDate || (prev?.manualDates ? prev.resultDate : defaultResultDate);
      const resolvedSampleAccDate = t.sampleAccDate || resolvedResultDate || '';
      const resolvedReqDate = t.reqDate || (prev?.manualDates ? prev.reqDate : (isMat ? (resolvedResultDate || end) : end));
      const resolvedAccDate = t.accDate || (prev?.manualDates ? prev.accDate : (isMat ? (resolvedResultDate || end) : end));

      nextDmhs.push({
        id: prev?.id || `DMHS-${t.id || `${sch.id}-${idx}`}`,
        taskId: t.id,
        scheduleId: sch.id,
        scheduleName: sch.name,
        section: sec,
        groupCode: autoGroupCode,
        groupTitle: grpTitle,
        startDate: start,
        endDate: end,
        locationCode: loc,
        docNo: autoNo,
        name: t.name || '',
        testContent: t.sampleName || t.testContent || '',
        hasMaterialSample: hasCustomMat,
        sampleDate: hasCustomMat ? resolvedSampleDate : '',
        resultDate: hasCustomMat ? resolvedResultDate : '',
        sampleAccDate: hasCustomMat ? resolvedSampleAccDate : '',
        reqDate: resolvedReqDate,
        accDate: resolvedAccDate,
        manualDates: Boolean(prev?.manualDates || t.reqDate || t.accDate || t.sampleDate || t.resultDate || t.sampleAccDate),
      });
    });
  });

  mgr.data.dmhsRows = nextDmhs;
  return nextDmhs;
}

// ==================== HELPER: QUẢN LÝ NHIỀU TIẾN ĐỘ (ĐỀU LIÊN KẾT DMHS) ====================
function getActiveScheduleRef(mgr) {
  const all = getAllSchedules(mgr);
  const activeId = mgr.activeScheduleId || 'hscl';
  const found = all.find((s) => s.id === activeId);
  if (found) return found;
  mgr.activeScheduleId = all[0].id;
  return all[0];
}

function commitScheduleChange(mgr) {
  const ref = getActiveScheduleRef(mgr);
  computeProjectSchedule(ref.tasks);
  if (ref.meta) {
    ref.meta.updatedAt = new Date().toISOString();
  }
  syncDmhsFromSchedule(mgr);
}

// ==================== TAB 3: TIẾN ĐỘ (MS PROJECT) ====================
export function renderVbaSchedule(mgr) {
  const allSchedules = getAllSchedules(mgr);
  const activeRef = getActiveScheduleRef(mgr);
  const tasks = activeRef.tasks;
  const { computed } = computeProjectSchedule(tasks);
  const dmhsCount = (mgr.data.dmhsRows || []).length;
  const collapsedGroups = mgr.collapsedScheduleGroups || new Set();

  let minDate = '';
  let maxDate = '';
  computed.forEach((t) => {
    if (t.startDate && (!minDate || t.startDate < minDate)) minDate = t.startDate;
    if (t.endDate && (!maxDate || t.endDate > maxDate)) maxDate = t.endDate;
  });
  if (!minDate) minDate = new Date().toISOString().slice(0, 10);
  if (!maxDate || maxDate < minDate) maxDate = addDays(minDate, 20);
  const totalSpan = Math.max(16, diffDays(minDate, maxDate) + 4);
  const activeZoom = mgr.ganttZoom || (totalSpan > 45 ? 'week' : 'day');
  const fitPaneW = mgr._lastGanttPaneWidth || 680;
  const pxPerDay = activeZoom === 'fit'
    ? Math.max(1.5, fitPaneW / totalSpan)
    : activeZoom === 'month'
      ? 3.5
      : activeZoom === 'week'
        ? 8
        : 20;
  const ganttW = Math.round(totalSpan * pxPerDay);

  // Gom nhóm Summary Tasks theo (section + groupTitle)
  const groups = [];
  const groupMap = new Map();
  computed.forEach((t, rawIdx) => {
    const gKey = `${t.section || 'B'}|||${t.groupTitle || 'CHUNG'}`;
    if (!groupMap.has(gKey)) {
      const grp = { key: gKey, section: t.section || 'B', title: t.groupTitle || 'CHUNG', items: [], minStart: t.startDate, maxEnd: t.endDate };
      groupMap.set(gKey, grp);
      groups.push(grp);
    }
    const g = groupMap.get(gKey);
    g.items.push({ ...t, rawIdx });
    if (t.startDate && (!g.minStart || t.startDate < g.minStart)) g.minStart = t.startDate;
    if (t.endDate && (!g.maxEnd || t.endDate > g.maxEnd)) g.maxEnd = t.endDate;
  });

  // Dựng cây phân cấp Summary nhiều tầng (tách theo ' › ') theo từng mục A / B
  const rowHeight = 36;
  const visibleRows = [];
  const rowPosByStt = new Map();
  const hasBothSections = groups.some((g) => g.section === 'A') && groups.some((g) => (g.section || 'B') !== 'A');
  ['A', 'B'].forEach((secCode) => {
    const secGroups = groups.filter((g) => (g.section === 'A' ? 'A' : 'B') === secCode);
    if (!secGroups.length) return;
    let secMinStart = '';
    let secMaxEnd = '';
    secGroups.forEach((g) => {
      if (g.minStart && (!secMinStart || g.minStart < secMinStart)) secMinStart = g.minStart;
      if (g.maxEnd && (!secMaxEnd || g.maxEnd > secMaxEnd)) secMaxEnd = g.maxEnd;
    });
    const secDays = secMinStart && secMaxEnd ? Math.max(1, diffDays(secMinStart, secMaxEnd) + 1) : 0;
    visibleRows.push({
      type: 'section',
      section: secCode,
      showCode: hasBothSections,
      title: secCode === 'A' ? 'VẬT LIỆU ĐẦU VÀO' : 'NGHIỆM THU CÔNG VIỆC',
      minStart: secMinStart,
      maxEnd: secMaxEnd,
      days: secDays,
    });

    const rootTree = { children: [], childMap: new Map() };
    secGroups.forEach((g) => {
      const parts = String(g.title || 'CHUNG').split(/\s*›\s*/).filter(Boolean);
      if (!parts.length) parts.push('CHUNG');
      let cur = rootTree;
      let accPath = '';
      parts.forEach((partName, depth) => {
        accPath = accPath ? `${accPath} › ${partName}` : partName;
        if (!cur.childMap.has(partName)) {
          const node = {
            name: partName,
            fullTitle: accPath,
            key: `${secCode}|||${accPath}`,
            section: secCode,
            depth,
            minStart: '',
            maxEnd: '',
            loc: g.items?.[0]?.locationCode || '',
            items: [],
            children: [],
            childMap: new Map(),
          };
          cur.childMap.set(partName, node);
          cur.children.push(node);
        }
        const node = cur.childMap.get(partName);
        if (g.minStart && (!node.minStart || g.minStart < node.minStart)) node.minStart = g.minStart;
        if (g.maxEnd && (!node.maxEnd || g.maxEnd > node.maxEnd)) node.maxEnd = g.maxEnd;
        if (depth === parts.length - 1) {
          node.items.push(...g.items);
          node.loc = g.items?.[0]?.locationCode || node.loc;
        }
        cur = node;
      });
    });

    const pushTreeNodes = (nodes, prefixNum = '') => {
      nodes.forEach((node, idx) => {
        const codeLabel = node.depth === 0 ? toRoman(idx + 1) : `${prefixNum}.${idx + 1}`;
        const gDays = node.minStart && node.maxEnd ? Math.max(1, diffDays(node.minStart, node.maxEnd) + 1) : 1;
        visibleRows.push({
          type: 'summary',
          group: {
            key: node.key,
            section: node.section,
            title: node.name,
            fullTitle: node.fullTitle,
            depth: node.depth,
            minStart: node.minStart,
            maxEnd: node.maxEnd,
            items: node.items,
            loc: node.loc,
          },
          roman: codeLabel,
          days: gDays,
        });
        if (!collapsedGroups.has(node.key)) {
          if (node.children.length) {
            pushTreeNodes(node.children, codeLabel);
          }
          node.items.forEach((t) => {
            const yCenter = visibleRows.length * rowHeight + rowHeight / 2;
            const xStart = Math.max(0, diffDays(minDate, t.startDate) * pxPerDay);
            const barW = t.days === 0 ? 10 : Math.max(pxPerDay, t.days * pxPerDay);
            rowPosByStt.set(t.stt, { xStart, xEnd: xStart + barW, yCenter });
            visibleRows.push({ type: 'task', task: { ...t, treeDepth: node.depth + 1 } });
          });
        }
      });
    };
    pushTreeNodes(rootTree.children);
  });

  // Sinh các đường SVG nối phụ thuộc
  const svgPaths = [];
  computed.forEach((t) => {
    const toPos = rowPosByStt.get(t.stt);
    if (!toPos || !t.deps.length) return;
    t.deps.forEach((d) => {
      const fromPos = rowPosByStt.get(d.stt);
      if (!fromPos) return;
      const sx = d.type === 'SS' ? fromPos.xStart : fromPos.xEnd;
      const sy = fromPos.yCenter;
      const ex = d.type === 'FF' ? toPos.xEnd : toPos.xStart;
      const ey = toPos.yCenter;
      const midX = sx + 6;
      const color = t.isCritical ? '#ef4444' : '#3b82f6';
      const pathD = `M ${sx} ${sy} L ${midX} ${sy} L ${midX} ${ey} L ${ex} ${ey}`;
      svgPaths.push(`<path d="${pathD}" fill="none" stroke="${color}" stroke-width="1.3" />`);
      svgPaths.push(`<polygon points="${ex},${ey} ${ex - 5},${ey - 3} ${ex - 5},${ey + 3}" fill="${color}" />`);
    });
  });

  // Header ngày trên Gantt (2 tầng: Tháng/Năm + Tuần/Ngày)
  const dayCells = [];
  const monthGroups = [];
  for (let i = 0; i < totalSpan; i++) {
    const dt = addDays(minDate, i);
    const parts = dt.split('-');
    const monthLabel = `${parts[1]}/${parts[0]}`;
    dayCells.push({ label: `${parts[2]}/${parts[1]}`, monthLabel, isWeekStart: i % 7 === 0 });
    const lastGrp = monthGroups[monthGroups.length - 1];
    if (lastGrp && lastGrp.label === monthLabel) {
      lastGrp.count += 1;
    } else {
      monthGroups.push({ label: monthLabel, startIdx: i, count: 1 });
    }
  }
  const totalBodyHeight = visibleRows.length * rowHeight;

  const undoStack = mgr.scheduleUndoById?.[activeRef.id] || [];
  const undoCount = undoStack.length;

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 3. Tiến độ (MS Project)</div>
    <div class="hscl-page-header" style="margin-bottom:8px;">
      <div>
        <h1 class="hscl-page-title" style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
          <span>Tiến độ công việc (MS Project)</span>
          <span style="font-size:0.72rem; font-weight:700; padding:2px 8px; border-radius:999px; background:#dcfce7; color:#15803d; border:1px solid #bbf7d0;">
            <i class="fa-solid fa-link"></i> ${esc(activeRef.name)} • Tự động đồng bộ DMHS
          </span>
        </h1>
        <p class="hscl-page-subtitle">Kéo thả tay nắm <code>⋮⋮</code> để sắp xếp công việc; nhập <code>Phụ thuộc</code> (VD: <code>7FS</code>, <code>8FF</code>, <code>5SS+2</code>) để tự động tính lịch &amp; đường găng đỏ.</p>
      </div>
      <div style="display:flex; gap:6px; flex-wrap:wrap; align-items:center;">
        <select id="vba-sch-selector" title="Chọn bảng tiến độ đang xem" style="padding:5px 9px; border:1px solid var(--border-color); border-radius:8px; background:var(--bg-card); color:var(--text-main); font-size:0.78rem; font-weight:700; max-width:250px;">
          ${allSchedules.map((s) => `<option value="${esc(s.id)}" ${activeRef.id === s.id ? 'selected' : ''}>${esc(s.name)} (${s.tasks.length})</option>`).join('')}
        </select>
        <button type="button" id="vba-sch-new-standalone" class="button button-primary button-sm" title="Thêm bảng tiến độ mới (tự động đồng bộ sang DMHS)">
          <i class="fa-solid fa-plus"></i> Thêm tiến độ
        </button>
        <button type="button" id="vba-sch-manage-list" class="button button-outline button-sm" title="Quản lý danh sách, đổi tên hoặc xóa các bảng tiến độ">
          <i class="fa-solid fa-list-check"></i> DS Tiến độ (${allSchedules.length})
        </button>
      </div>
    </div>

    <div style="display:flex; gap:8px; flex-wrap:wrap; align-items:center; margin-bottom:10px;">
      <button type="button" id="vba-sch-move-selected" class="button button-outline button-sm" style="display:none; color:#2563eb; border-color:#93c5fd; background:#eff6ff;" title="Di chuyển các công việc đã chọn sang nhóm hoặc vị trí khác">
        <i class="fa-solid fa-arrows-up-down-left-right"></i> Di chuyển (<span id="vba-sch-move-count">0</span>)
      </button>
      <button type="button" id="vba-sch-copy-selected" class="button button-outline button-sm" style="display:none; color:#059669; border-color:#6ee7b7; background:#ecfdf5;" title="Sao chép các công việc đã chọn sang nhóm hoặc vị trí khác">
        <i class="fa-solid fa-copy"></i> Sao chép (<span id="vba-sch-copy-count">0</span>)
      </button>
      <button type="button" id="vba-sch-del-selected" class="button button-outline button-sm" style="display:none; color:#dc2626; border-color:#fca5a5; background:#fef2f2;" title="Xóa các công việc đã tick chọn">
        <i class="fa-solid fa-trash"></i> Xóa đã chọn (<span id="vba-sch-sel-count">0</span>)
      </button>
      <button type="button" id="vba-sch-undo" class="button button-outline button-sm" ${undoCount === 0 ? 'disabled style="opacity:0.5; cursor:not-allowed;"' : 'style="color:#b45309; border-color:#fcd34d; background:#fffbeb;"'} title="Hoàn tác thao tác vừa thực hiện (Ctrl+Z)">
        <i class="fa-solid fa-rotate-left"></i> Quay lại${undoCount > 0 ? ` (${undoCount})` : ''}
      </button>
      <button type="button" id="vba-sch-seed" class="button button-outline button-sm"><i class="fa-solid fa-wand-magic-sparkles"></i> Nạp mẫu</button>
      <input type="file" id="vba-sch-import-inp" accept=".xlsx,.xls,.csv,.xml,.mpp" style="display:none;">
      <button type="button" id="vba-sch-import" class="button button-outline button-sm" title="Hỗ trợ Excel (.xlsx/.xls/.csv), MS Project XML (.xml) và kiểm tra file .mpp"><i class="fa-solid fa-file-import"></i> Nhập Excel / Project</button>
      <button type="button" id="vba-sch-export-xlsx" class="button button-outline button-sm" style="color:#059669; border-color:#6ee7b7;"><i class="fa-solid fa-file-excel"></i> Xuất Project Excel</button>
      <button type="button" id="vba-sch-print-settings" class="button button-outline button-sm" title="Cài đặt tiêu đề tiến độ & thành phần ký khi in"><i class="fa-solid fa-sliders"></i> Cài đặt in</button>
      <button type="button" id="vba-sch-print" class="button button-outline button-sm" style="color:#dc2626; border-color:#fca5a5;" title="In / Xuất PDF tiến độ kèm tiêu đề & thành phần ký"><i class="fa-solid fa-print"></i> In tiến độ</button>
      <button type="button" id="vba-sch-add-group" class="button button-outline button-sm"><i class="fa-solid fa-folder-plus"></i> Thêm nhóm</button>
      ${tasks.length > 0 ? (() => {
        const allGroupDepths = new Map();
        tasks.forEach((t) => {
          const sec = (t.section || 'B') === 'A' ? 'A' : 'B';
          const parts = String(t.groupTitle || 'CHUNG').split(/\s*›\s*/).filter(Boolean);
          let acc = '';
          parts.forEach((p, d) => {
            acc = acc ? `${acc} › ${p}` : p;
            allGroupDepths.set(`${sec}|||${acc}`, d);
          });
        });
        let minCollapsedDepth = Infinity;
        let maxOpenDepth = -1;
        allGroupDepths.forEach((d, k) => {
          if (collapsedGroups.has(k)) {
            if (d < minCollapsedDepth) minCollapsedDepth = d;
          } else if (d > maxOpenDepth) {
            maxOpenDepth = d;
          }
        });
        const canExpand = minCollapsedDepth < Infinity;
        const canCollapse = maxOpenDepth >= 0;
        return `
          <div style="display:inline-flex; border:1px solid var(--border-color); border-radius:8px; overflow:hidden; background:var(--bg-card);">
            <button type="button" id="vba-sch-collapse-step" ${!canCollapse ? 'disabled style="opacity:0.45; cursor:not-allowed; border:none; padding:4px 8px; font-size:0.73rem; font-weight:700; background:transparent; color:var(--text-secondary);"' : 'style="border:none; padding:4px 8px; font-size:0.73rem; font-weight:700; cursor:pointer; background:transparent; color:var(--text-secondary);"'} title="Thu gọn dần từng cấp ngược lại">
              <i class="fa-solid fa-angles-up"></i> Thu cấp
            </button>
            <button type="button" id="vba-sch-expand-step" ${!canExpand ? 'disabled style="opacity:0.45; cursor:not-allowed; border:none; border-left:1px solid var(--border-color); padding:4px 8px; font-size:0.73rem; font-weight:700; background:transparent; color:var(--text-secondary);"' : 'style="border:none; border-left:1px solid var(--border-color); padding:4px 8px; font-size:0.73rem; font-weight:700; cursor:pointer; background:transparent; color:var(--text-secondary);"'} title="Mở dần từng cấp">
              <i class="fa-solid fa-angles-down"></i> Mở cấp
            </button>
          </div>
        `;
      })() : ''}
      <div style="display:inline-flex; border:1px solid var(--border-color); border-radius:8px; overflow:hidden; background:var(--bg-card);" title="Thu phóng hiển thị nhiều tuần trên biểu đồ Gantt">
        ${[
          { id: 'day', label: 'Ngày' },
          { id: 'week', label: 'Tuần' },
          { id: 'month', label: 'Tháng' },
          { id: 'fit', label: 'Vừa khung' },
        ].map((z) => `<button type="button" class="vba-gantt-zoom-btn" data-zoom="${z.id}" style="border:none; padding:4px 8px; font-size:0.73rem; font-weight:700; cursor:pointer; background:${activeZoom === z.id ? 'var(--primary)' : 'transparent'}; color:${activeZoom === z.id ? '#fff' : 'var(--text-secondary)'};">${z.label}</button>`).join('')}
      </div>
    </div>

    ${tasks.length === 0 ? `
      <div class="hscl-settings-card" style="text-align:center; padding:36px; color:var(--text-muted);">
        Chưa có công việc nào. Bấm <strong>Nạp mẫu</strong>, <strong>Nhập Excel</strong> hoặc <strong>Thêm nhóm</strong> để lập tiến độ MS Project.
      </div>
    ` : `
      <div class="msp-split-wrap">
        <div class="msp-grid-pane">
          <table class="msp-table">
            <thead>
              <tr>
                <th style="width:22px;"></th>
                <th style="width:26px; text-align:center;" title="Chọn tất cả (giữ Shift để chọn nhiều dòng liên tiếp)">
                  <input type="checkbox" id="msp-check-all" style="cursor:pointer;">
                </th>
                <th style="width:32px; text-align:center;">TT</th>
                <th style="width:165px;">Công việc</th>
                <th style="width:40px; text-align:center;">Ngày</th>
                <th style="width:104px; text-align:center;">Bắt đầu</th>
                <th style="width:76px; text-align:center;">Kết thúc</th>
                <th style="width:62px; text-align:center;">Phụ thuộc</th>
                <th style="width:58px; text-align:center;">HS</th>
              </tr>
            </thead>
            <tbody>
              ${visibleRows.map((vr) => {
                if (vr.type === 'section') {
                  const isMatSec = vr.section === 'A';
                  return `
                    <tr class="msp-section-row" style="height:${rowHeight}px; background:${isMatSec ? '#eff6ff' : '#ecfdf5'};">
                      <td></td>
                      <td></td>
                      <td style="text-align:center; font-weight:900; color:${isMatSec ? '#1d4ed8' : '#047857'};">${vr.showCode ? esc(vr.section) : ''}</td>
                      <td style="font-weight:900; font-size:0.78rem; letter-spacing:0.02em; color:${isMatSec ? '#1e40af' : '#065f46'};">${esc(vr.title)}</td>
                      <td style="text-align:center; font-weight:800; color:${isMatSec ? '#1e40af' : '#065f46'};">${vr.days ? `${vr.days}d` : ''}</td>
                      <td style="font-size:0.74rem; font-weight:700; text-align:center; color:${isMatSec ? '#1e40af' : '#065f46'};">${fmtDate(vr.minStart)}</td>
                      <td style="font-size:0.74rem; font-weight:700; text-align:center; color:${isMatSec ? '#1e40af' : '#065f46'};">${fmtDate(vr.maxEnd)}</td>
                      <td colspan="2"></td>
                    </tr>
                  `;
                }
                if (vr.type === 'summary') {
                  const g = vr.group;
                  const isCol = collapsedGroups.has(g.key);
                  const isMatSec = (g.section || 'B') === 'A';
                  const indentPx = (g.depth || 0) * 12;
                  return `
                    <tr class="msp-summary-row" style="height:${rowHeight}px; ${g.depth > 0 ? 'background:rgba(148,163,184,0.06);' : ''}">
                      <td></td>
                      <td style="text-align:center;" title="Chọn / bỏ chọn toàn bộ công việc trong nhóm này">
                        <input type="checkbox" class="msp-grp-chk" data-grp-key="${esc(g.key)}" style="cursor:pointer;">
                      </td>
                      <td style="text-align:center; font-weight:800; font-size:${g.depth > 0 ? '0.7rem' : '0.77rem'}; color:${isMatSec ? '#1d4ed8' : '#047857'};">${esc(vr.roman)}</td>
                      <td style="font-weight:800; overflow:hidden;">
                        <div style="display:flex; align-items:center; width:100%; min-width:0; padding-left:${indentPx}px; box-sizing:border-box;">
                          <span class="msp-toggle-grp" data-grp-key="${esc(g.key)}" style="cursor:pointer; flex:1; min-width:0; white-space:nowrap; overflow:hidden; text-overflow:ellipsis;" title="${esc(g.fullTitle || g.title)} (Bấm để thu gọn/mở rộng)">
                            <i class="fa-solid ${isCol ? 'fa-caret-right' : 'fa-caret-down'}" style="margin-right:4px;"></i>
                            ${esc(g.title)}
                            ${g.loc ? `<span style="font-size:0.66rem; font-weight:700; color:var(--text-muted); margin-left:3px;">[${esc(g.loc)}]</span>` : ''}
                          </span>
                        </div>
                      </td>
                      <td style="text-align:center; font-weight:700;">${vr.days}d</td>
                      <td style="font-size:0.74rem; text-align:center;">${fmtDate(g.minStart)}</td>
                      <td style="font-size:0.74rem; text-align:center;">${fmtDate(g.maxEnd)}</td>
                      <td colspan="2" style="text-align:center; white-space:nowrap;">
                        <div style="display:inline-flex; align-items:center; gap:3px; justify-content:center;">
                          <button type="button" class="button button-outline button-sm msp-edit-grp" data-grp-key="${esc(g.key)}" title="Sửa tên nhóm / Phần / Mã VT" style="padding:1px 5px; font-size:0.66rem;">
                            <i class="fa-solid fa-pen"></i>
                          </button>
                          <button type="button" class="button button-outline button-sm msp-add-subgrp" data-grp-key="${esc(g.key)}" title="Thêm phần nhỏ (nhóm con) bên trong" style="padding:1px 5px; font-size:0.66rem;">
                            <i class="fa-solid fa-folder-plus"></i>
                          </button>
                          <button type="button" class="button button-outline button-sm msp-add-to-grp" data-grp-key="${esc(g.key)}" title="Thêm công việc vào nhóm này" style="padding:1px 5px; font-size:0.66rem;">
                            <i class="fa-solid fa-plus"></i>
                          </button>
                        </div>
                      </td>
                    </tr>
                  `;
                }
                const t = vr.task;
                return `
                  <tr class="msp-task-row" data-raw-idx="${t.rawIdx}" style="height:${rowHeight}px;">
                    <td class="msp-drag-handle" title="Kéo thả để sắp xếp thứ tự"><i class="fa-solid fa-grip-vertical"></i></td>
                    <td class="msp-chk-cell" style="text-align:center;" title="Click hoặc ấn giữ chuột kéo để chọn nhiều công việc"><input type="checkbox" class="msp-row-chk" data-raw-idx="${t.rawIdx}" data-grp-key="${esc(`${(t.section || 'B') === 'A' ? 'A' : 'B'}|||${t.groupTitle || 'CHUNG'}`)}" style="cursor:pointer;"></td>
                    <td style="text-align:center; font-weight:700;">${t.stt}</td>
                    <td>
                      <input type="text" class="hscl-sch-inp" data-idx="${t.rawIdx}" data-field="name" value="${esc(t.name || '')}" title="${esc(t.name || '')}" style="width:100%; padding-left:${Math.min(20, (t.treeDepth || 1) * 8)}px; font-weight:600;">
                    </td>
                    <td style="text-align:center;"><input type="number" class="hscl-sch-inp" data-idx="${t.rawIdx}" data-field="days" value="${t.days}" min="0" style="width:100%; text-align:center; margin:0 auto;"></td>
                    <td style="text-align:center;"><input type="date" class="hscl-sch-inp" data-idx="${t.rawIdx}" data-field="startDate" value="${esc(t.startDate || '')}" style="width:100%; text-align:center; font-size:0.71rem; padding:2px 2px;"></td>
                    <td style="font-size:0.72rem; white-space:nowrap; text-align:center;">${fmtDate(t.endDate)}</td>
                    <td style="text-align:center;"><input type="text" class="hscl-sch-inp" data-idx="${t.rawIdx}" data-field="dep" value="${esc(t.dep || '')}" placeholder="1FS" style="width:100%; text-align:center; margin:0 auto;"></td>
                    <td style="text-align:center; white-space:nowrap;">
                      ${(() => {
                        const hasMat = Boolean(t.hasMaterialSample || t.sampleDate || t.resultDate || t.sampleAccDate || t.sampleName || t.testContent || (t.section || 'B') === 'A');
                        const hasAcc = Boolean(t.reqDate || t.accDate);
                        const tipParts = [];
                        if (hasMat) {
                          tipParts.push(`[Vật liệu] ${t.sampleName || t.testContent || 'Có lấy mẫu'}`);
                          if (t.sampleDate) tipParts.push(`Lấy mẫu: ${fmtDate(t.sampleDate)}`);
                          if (t.resultDate) tipParts.push(`KQ: ${fmtDate(t.resultDate)}`);
                          if (t.sampleAccDate) tipParts.push(`NT mẫu: ${fmtDate(t.sampleAccDate)}`);
                        }
                        if (t.reqDate) tipParts.push(`YC NT CV: ${fmtDate(t.reqDate)}`);
                        if (t.accDate) tipParts.push(`NT CV: ${fmtDate(t.accDate)}`);
                        const tip = tipParts.length ? tipParts.join(' | ') : 'Thiết lập hồ sơ lấy mẫu vật liệu, nghiệm thu hoặc xóa công việc';
                        const badges = [];
                        if (hasMat) badges.push('<span style="background:#dbeafe; color:#1d4ed8; padding:0 4px; border-radius:3px; font-size:0.64rem; font-weight:700;">VL</span>');
                        if (hasAcc) badges.push('<span style="background:#dcfce7; color:#15803d; padding:0 4px; border-radius:3px; font-size:0.64rem; font-weight:700;">NT</span>');
                        if (!badges.length) badges.push('<span style="font-size:0.68rem; color:var(--text-muted);"><i class="fa-solid fa-clipboard-check"></i> HS</span>');
                        return `<button type="button" class="button button-outline button-sm vba-sch-qc-meta" data-idx="${t.rawIdx}" style="padding:2px 6px; display:inline-flex; align-items:center; gap:3px; border-color:${hasMat || hasAcc ? '#93c5fd' : 'var(--border-color)'};" title="${esc(tip)}">${badges.join('')}</button>`;
                      })()}
                    </td>
                  </tr>
                `;
              }).join('')}
            </tbody>
          </table>
        </div>

        <div class="msp-gantt-pane">
          <div style="width:${ganttW}px; position:relative;">
            <div class="msp-gantt-header" style="width:${ganttW}px;">
              ${monthGroups.map((mg) => `
                <div class="msp-month-hdr" style="left:${mg.startIdx * pxPerDay}px; width:${mg.count * pxPerDay}px;">
                  ${mg.count * pxPerDay >= 42 ? `Tháng ${mg.label}` : mg.label}
                </div>
              `).join('')}
              ${(() => {
                const weekStep = pxPerDay < 5 ? 4 : pxPerDay < 10 ? 2 : 1;
                let weekCounter = 0;
                return dayCells.map((dc, i) => {
                  if (!dc.isWeekStart) return '';
                  const showLabel = weekCounter % weekStep === 0;
                  weekCounter += 1;
                  const spanDays = Math.min(7 * weekStep, dayCells.length - i);
                  return showLabel ? `
                    <div class="msp-day-hdr week-start" style="left:${i * pxPerDay}px; width:${spanDays * pxPerDay}px; justify-content:center; padding-left:0; text-align:center;">
                      ${dc.label}
                    </div>
                  ` : '';
                }).join('');
              })()}
            </div>

            <div class="msp-gantt-body" style="position:relative; width:${ganttW}px; height:${totalBodyHeight}px;">
              ${dayCells.map((dc, i) => `<div class="msp-grid-col ${dc.isWeekStart ? 'week-start' : ''}" style="left:${i * pxPerDay}px; width:${pxPerDay}px;"></div>`).join('')}

              <svg class="msp-gantt-svg" width="${ganttW}" height="${totalBodyHeight}" style="position:absolute; top:0; left:0; pointer-events:none; z-index:2;">
                ${svgPaths.join('')}
              </svg>

              ${visibleRows.map((vr, rowIdx) => {
                const topPx = rowIdx * rowHeight;
                if (vr.type === 'section') {
                  const sx = vr.minStart ? Math.max(0, diffDays(minDate, vr.minStart) * pxPerDay) : 0;
                  const sw = vr.days ? Math.max(pxPerDay, vr.days * pxPerDay) : 0;
                  return `
                    <div class="msp-gantt-row msp-section-bg" style="top:${topPx}px; height:${rowHeight}px; width:${ganttW}px; background:${vr.section === 'A' ? 'rgba(59,130,246,0.06)' : 'rgba(16,185,129,0.06)'};">
                      ${sw > 0 ? `<div class="msp-summary-bar" style="left:${sx}px; width:${sw}px; background:${vr.section === 'A' ? '#1d4ed8' : '#047857'};"></div>` : ''}
                    </div>
                  `;
                }
                if (vr.type === 'summary') {
                  const g = vr.group;
                  const sx = Math.max(0, diffDays(minDate, g.minStart) * pxPerDay);
                  const sw = Math.max(pxPerDay, vr.days * pxPerDay);
                  return `
                    <div class="msp-gantt-row msp-summary-bg" style="top:${topPx}px; height:${rowHeight}px; width:${ganttW}px;">
                      <div class="msp-summary-bar" style="left:${sx}px; width:${sw}px;"></div>
                    </div>
                  `;
                }
                const t = vr.task;
                const sx = Math.max(0, diffDays(minDate, t.startDate) * pxPerDay);
                const bw = t.days === 0 ? 10 : Math.max(pxPerDay, t.days * pxPerDay);
                const depsAttr = esc(JSON.stringify(t.deps || []));
                if (t.days === 0) {
                  return `
                    <div class="msp-gantt-row" data-task-stt="${t.stt}" data-sx="${sx}" data-ex="${sx + bw}" data-deps="${depsAttr}" data-critical="${t.isCritical ? '1' : '0'}" style="top:${topPx}px; height:${rowHeight}px; width:${ganttW}px;">
                      <div class="msp-milestone-diamond" style="left:${sx}px;" title="${esc(t.name)} (${fmtDate(t.startDate)})"></div>
                    </div>
                  `;
                }
                return `
                  <div class="msp-gantt-row" data-task-stt="${t.stt}" data-sx="${sx}" data-ex="${sx + bw}" data-deps="${depsAttr}" data-critical="${t.isCritical ? '1' : '0'}" style="top:${topPx}px; height:${rowHeight}px; width:${ganttW}px;">
                    <div class="msp-task-bar ${t.isCritical ? 'critical' : 'normal'}" style="left:${sx}px; width:${bw}px;" title="${esc(t.name)}: ${fmtDate(t.startDate)} → ${fmtDate(t.endDate)} (${t.days}d)"></div>
                  </div>
                `;
              }).join('')}
            </div>
          </div>
        </div>
      </div>
      <div style="margin-top:8px; font-size:0.75rem; color:var(--text-muted); display:flex; gap:14px; flex-wrap:wrap;">
        <span><span style="display:inline-block;width:12px;height:8px;background:#1e293b;margin-right:4px;"></span>Nhóm (Summary)</span>
        <span><span style="display:inline-block;width:12px;height:8px;background:#3b82f6;margin-right:4px;"></span>Công việc thường</span>
        <span><span style="display:inline-block;width:12px;height:8px;background:#ef4444;margin-right:4px;"></span>Đường găng (Critical Path)</span>
        <span>◆ Mốc (0 ngày)</span>
      </div>
    `}
  `;
}

export function bindVbaSchedule(mgr, root) {
  const activeRef = getActiveScheduleRef(mgr);
  const pushScheduleUndo = () => {
    if (!mgr.scheduleUndoById) mgr.scheduleUndoById = {};
    const curRef = getActiveScheduleRef(mgr);
    if (!Array.isArray(mgr.scheduleUndoById[curRef.id])) mgr.scheduleUndoById[curRef.id] = [];
    const snap = JSON.parse(JSON.stringify(curRef.tasks || []));
    mgr.scheduleUndoById[curRef.id].push(snap);
    if (mgr.scheduleUndoById[curRef.id].length > 25) mgr.scheduleUndoById[curRef.id].shift();
  };

  root.querySelector('#vba-sch-selector')?.addEventListener('change', (e) => {
    mgr.activeScheduleId = e.target.value || 'hscl';
    mgr.render();
  });

  const openStandaloneCreateOrRenameModal = ({ mode = 'create', item = null }) => {
    document.getElementById('hscl-standalone-sch-modal')?.remove();
    const isEdit = mode === 'edit' && item;
    const dlg = document.createElement('div');
    dlg.id = 'hscl-standalone-sch-modal';
    dlg.className = 'modal-overlay';
    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 460px; width: 92vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-calendar-plus" style="color: var(--primary); margin-right: 6px;"></i>${isEdit ? 'Sửa thông tin Tiến độ' : 'Thêm bảng Tiến độ mới'}</h3>
          <button type="button" class="btn-close-std-sch" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <form id="form-hscl-std-sch">
          <div class="modal-body" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 10px;">
            <div style="font-size:0.78rem; color:var(--text-muted); background:var(--bg-card-subtle); padding:8px 10px; border-radius:6px; border:1px solid var(--border-color);">
              Mỗi bảng tiến độ đều <strong>tự động đồng bộ sang Danh mục Hồ sơ (DMHS)</strong> và quản lý theo tên tiến độ này.
            </div>
            <div>
              <label style="display:block; font-size:0.78rem; font-weight:600; margin-bottom:4px;">Tên bảng tiến độ *</label>
              <input type="text" id="inp-std-sch-name" value="${esc(isEdit ? item.name : '')}" required placeholder="VD: Tiến độ Kết cấu, Tiến độ Hoàn thiện Tháp A, M&E..." style="width:100%; padding:8px 10px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
            </div>
            <div>
              <label style="display:block; font-size:0.78rem; font-weight:600; margin-bottom:4px;">Ghi chú / Mô tả</label>
              <input type="text" id="inp-std-sch-desc" value="${esc(isEdit ? (item.description || '') : '')}" placeholder="VD: Theo dõi hạng mục hoàn thiện..." style="width:100%; padding:8px 10px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
            </div>
          </div>
          <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" class="button button-outline button-sm btn-close-std-sch">Hủy</button>
            <button type="submit" class="button button-primary button-sm">${isEdit ? 'Lưu thay đổi' : 'Tạo & Mở bảng'}</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-std-sch').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });
    setTimeout(() => dlg.querySelector('#inp-std-sch-name')?.focus(), 20);

    dlg.querySelector('#form-hscl-std-sch')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const name = dlg.querySelector('#inp-std-sch-name')?.value?.trim();
      if (!name) return;
      const description = dlg.querySelector('#inp-std-sch-desc')?.value?.trim() || '';
      if (!Array.isArray(mgr.data.standaloneSchedules)) mgr.data.standaloneSchedules = [];
      if (isEdit) {
        if (item.id === 'hscl') {
          mgr.data.hsclScheduleName = name;
          mgr.data.hsclScheduleDesc = description;
        } else {
          const found = mgr.data.standaloneSchedules.find((x) => x.id === item.id);
          if (found) {
            found.name = name;
            found.description = description;
            found.updatedAt = new Date().toISOString();
          }
        }
        syncDmhsFromSchedule(mgr);
      } else {
        const newId = `SCH-${Date.now()}`;
        mgr.data.standaloneSchedules.push({
          id: newId,
          name,
          description,
          tasks: [],
          printConfig: null,
          updatedAt: new Date().toISOString(),
        });
        mgr.activeScheduleId = newId;
        syncDmhsFromSchedule(mgr);
      }
      mgr.saveLocal();
      closeDlg();
      mgr.render();
      mgr.showToast(isEdit ? `Đã cập nhật tiến độ "${name}" & đồng bộ DMHS!` : `Đã thêm tiến độ "${name}"!`, 'success');
    });
  };

  root.querySelector('#vba-sch-new-standalone')?.addEventListener('click', () => {
    openStandaloneCreateOrRenameModal({ mode: 'create' });
  });

  root.querySelector('#vba-sch-manage-list')?.addEventListener('click', () => {
    document.getElementById('hscl-sch-list-modal')?.remove();
    const dlg = document.createElement('div');
    dlg.id = 'hscl-sch-list-modal';
    dlg.className = 'modal-overlay';

    const renderListModal = () => {
      const allSchs = getAllSchedules(mgr);
      const calcSpanText = (arr) => {
        if (!arr || !arr.length) return 'Chưa có công việc';
        let minD = '';
        let maxD = '';
        arr.forEach((t) => {
          if (t.startDate && (!minD || t.startDate < minD)) minD = t.startDate;
          if (t.endDate && (!maxD || t.endDate > maxD)) maxD = t.endDate;
        });
        return minD && maxD ? `${fmtDate(minD)} → ${fmtDate(maxD)}` : `${arr.length} dòng`;
      };

      dlg.innerHTML = `
        <div class="modal-container" style="max-width: 760px; width: 94vw; max-height: 86vh; display: flex; flex-direction: column;">
          <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
            <h3 style="margin: 0; font-size: 0.98rem;"><i class="fa-solid fa-list-check" style="color: var(--primary); margin-right: 6px;"></i>Danh sách quản lý các Tiến độ</h3>
            <div style="display:flex; gap:8px; align-items:center;">
              <button type="button" id="btn-sch-list-create" class="button button-primary button-sm"><i class="fa-solid fa-plus"></i> Thêm tiến độ</button>
              <button type="button" class="btn-close-sch-list" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
            </div>
          </div>
          <div class="modal-body" style="padding: 14px 18px; overflow-y: auto; display: flex; flex-direction: column; gap: 10px;">
            ${allSchs.map((s) => {
              const sTasks = Array.isArray(s.tasks) ? s.tasks : [];
              const isCur = (mgr.activeScheduleId || 'hscl') === s.id;
              return `
                <div style="display:flex; justify-content:space-between; align-items:center; flex-wrap:wrap; gap:10px; padding:12px; border:1px solid ${isCur ? 'var(--primary)' : 'var(--border-color)'}; border-radius:10px; background:var(--bg-card);">
                  <div>
                    <div style="display:flex; align-items:center; gap:8px; flex-wrap:wrap;">
                      <strong style="font-size:0.9rem;">${esc(s.name)}</strong>
                      <span style="font-size:0.7rem; font-weight:700; padding:2px 7px; border-radius:999px; background:#dcfce7; color:#15803d;">Liên kết DMHS</span>
                    </div>
                    <div style="font-size:0.76rem; color:var(--text-muted); margin-top:3px;">${sTasks.length} công việc • ${calcSpanText(sTasks)}${s.description ? ` • ${esc(s.description)}` : ''}</div>
                  </div>
                  <div style="display:flex; gap:6px; align-items:center;">
                    <button type="button" class="button ${isCur ? 'button-primary' : 'button-outline'} button-sm btn-open-sch-item" data-sch-id="${esc(s.id)}">${isCur ? 'Đang mở' : 'Mở bảng'}</button>
                    <button type="button" class="button button-outline button-sm btn-rename-sch-item" data-sch-id="${esc(s.id)}" title="Đổi tên / Mô tả"><i class="fa-solid fa-pen"></i></button>
                    ${allSchs.length > 1 ? `<button type="button" class="button button-outline button-sm btn-del-sch-item" data-sch-id="${esc(s.id)}" style="color:var(--danger); border-color:#fecaca;" title="Xóa tiến độ &amp; DMHS tương ứng"><i class="fa-solid fa-trash"></i></button>` : ''}
                  </div>
                </div>
              `;
            }).join('')}
          </div>
          <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end;">
            <button type="button" class="button button-outline button-sm btn-close-sch-list">Đóng</button>
          </div>
        </div>
      `;

      dlg.querySelectorAll('.btn-close-sch-list').forEach((b) => b.addEventListener('click', () => dlg.remove()));
      dlg.querySelector('#btn-sch-list-create')?.addEventListener('click', () => {
        dlg.remove();
        openStandaloneCreateOrRenameModal({ mode: 'create' });
      });
      dlg.querySelectorAll('.btn-open-sch-item').forEach((b) => {
        b.addEventListener('click', () => {
          mgr.activeScheduleId = b.getAttribute('data-sch-id') || 'hscl';
          dlg.remove();
          mgr.render();
        });
      });
      dlg.querySelectorAll('.btn-rename-sch-item').forEach((b) => {
        b.addEventListener('click', () => {
          const item = getAllSchedules(mgr).find((x) => x.id === b.getAttribute('data-sch-id'));
          if (!item) return;
          dlg.remove();
          openStandaloneCreateOrRenameModal({ mode: 'edit', item });
        });
      });
      dlg.querySelectorAll('.btn-del-sch-item').forEach((b) => {
        b.addEventListener('click', () => {
          const sid = b.getAttribute('data-sch-id');
          const item = getAllSchedules(mgr).find((x) => x.id === sid);
          if (!item) return;
          openScheduleConfirmModal({
            title: 'Xóa bảng tiến độ',
            message: `Bạn có chắc chắn muốn xóa bảng tiến độ "${item.name}"? Các mục DMHS thuộc tiến độ này cũng sẽ tự động bị xóa theo.`,
            confirmLabel: 'Xóa tiến độ',
            onConfirm: () => {
              if (sid === 'hscl') {
                const nextMain = (mgr.data.standaloneSchedules || []).shift();
                if (nextMain) {
                  mgr.data.scheduleTasks = Array.isArray(nextMain.tasks) ? nextMain.tasks : [];
                  mgr.data.hsclScheduleName = nextMain.name || 'Tiến độ tổng thể';
                  mgr.data.hsclScheduleDesc = nextMain.description || '';
                  mgr.data.schedulePrintConfig = nextMain.printConfig || null;
                } else {
                  mgr.data.scheduleTasks = [];
                }
                mgr.activeScheduleId = 'hscl';
              } else {
                mgr.data.standaloneSchedules = (mgr.data.standaloneSchedules || []).filter((x) => x.id !== sid);
                if (mgr.activeScheduleId === sid) mgr.activeScheduleId = 'hscl';
              }
              syncDmhsFromSchedule(mgr);
              mgr.saveLocal();
              renderListModal();
              mgr.render();
              mgr.showToast(`Đã xóa tiến độ "${item.name}" và cập nhật DMHS.`, 'info');
            },
          });
        });
      });
    };

    document.body.appendChild(dlg);
    dlg.addEventListener('click', (e) => { if (e.target === dlg) dlg.remove(); });
    renderListModal();
  });

  root.querySelector('#vba-sch-undo')?.addEventListener('click', () => {
    const curRef = getActiveScheduleRef(mgr);
    const stack = mgr.scheduleUndoById?.[curRef.id];
    if (!Array.isArray(stack) || !stack.length) return;
    curRef.setTasks(stack.pop());
    commitScheduleChange(mgr);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast('Đã quay lại thao tác trước đó!', 'info');
  });

  // Chọn nhiều dòng công việc / chọn cả nhóm (hỗ trợ Shift+Click & kéo) để Xóa / Di chuyển / Sao chép
  const rowChks = Array.from(root.querySelectorAll('.msp-row-chk'));
  const grpChks = Array.from(root.querySelectorAll('.msp-grp-chk'));
  const checkAllEl = root.querySelector('#msp-check-all');
  const moveSelBtn = root.querySelector('#vba-sch-move-selected');
  const copySelBtn = root.querySelector('#vba-sch-copy-selected');
  const delSelBtn = root.querySelector('#vba-sch-del-selected');
  const moveCountEl = root.querySelector('#vba-sch-move-count');
  const copyCountEl = root.querySelector('#vba-sch-copy-count');
  const selCountEl = root.querySelector('#vba-sch-sel-count');
  const checkedCollapsedGrps = new Set();
  let lastCheckedIdx = -1;

  const isGrpMatch = (taskGrpKey, targetGrpKey) => (
    taskGrpKey === targetGrpKey || taskGrpKey.startsWith(`${targetGrpKey} › `)
  );

  const getTaskGrpKey = (t) => `${(t.section || 'B') === 'A' ? 'A' : 'B'}|||${t.groupTitle || 'CHUNG'}`;

  const getSelectedRawIndices = () => {
    const selected = new Set();
    rowChks.forEach((c) => {
      if (c.checked) selected.add(Number(c.getAttribute('data-raw-idx')));
    });
    if (checkedCollapsedGrps.size > 0) {
      const allTasks = getActiveScheduleRef(mgr).tasks;
      allTasks.forEach((t, idx) => {
        const tk = getTaskGrpKey(t);
        for (const gk of checkedCollapsedGrps) {
          if (isGrpMatch(tk, gk)) {
            selected.add(idx);
            break;
          }
        }
      });
    }
    return selected;
  };

  const updateMultiSelectUI = () => {
    const selectedSet = getSelectedRawIndices();
    const checkedCount = selectedSet.size;
    let visibleChecked = 0;
    rowChks.forEach((c) => {
      if (c.checked) visibleChecked += 1;
      c.closest('tr')?.classList.toggle('is-selected-row', c.checked);
    });
    const allTasks = getActiveScheduleRef(mgr).tasks;
    grpChks.forEach((gc) => {
      const gk = gc.getAttribute('data-grp-key') || '';
      let totalInGrp = 0;
      let checkedInGrp = 0;
      allTasks.forEach((t, idx) => {
        if (isGrpMatch(getTaskGrpKey(t), gk)) {
          totalInGrp += 1;
          if (selectedSet.has(idx)) checkedInGrp += 1;
        }
      });
      gc.checked = totalInGrp > 0 && checkedInGrp === totalInGrp;
      gc.indeterminate = checkedInGrp > 0 && checkedInGrp < totalInGrp;
    });
    if (selCountEl) selCountEl.textContent = String(checkedCount);
    if (moveCountEl) moveCountEl.textContent = String(checkedCount);
    if (copyCountEl) copyCountEl.textContent = String(checkedCount);
    if (delSelBtn) delSelBtn.style.display = checkedCount > 0 ? 'inline-flex' : 'none';
    if (moveSelBtn) moveSelBtn.style.display = checkedCount > 0 ? 'inline-flex' : 'none';
    if (copySelBtn) copySelBtn.style.display = checkedCount > 0 ? 'inline-flex' : 'none';
    if (checkAllEl) {
      checkAllEl.checked = rowChks.length > 0 && visibleChecked === rowChks.length;
      checkAllEl.indeterminate = visibleChecked > 0 && visibleChecked < rowChks.length;
    }
  };

  grpChks.forEach((gc) => {
    gc.addEventListener('click', (e) => {
      e.stopPropagation();
      const gk = gc.getAttribute('data-grp-key') || '';
      const nextState = gc.checked;
      if (nextState) checkedCollapsedGrps.add(gk);
      else {
        checkedCollapsedGrps.delete(gk);
        Array.from(checkedCollapsedGrps).forEach((k) => {
          if (isGrpMatch(k, gk) || isGrpMatch(gk, k)) checkedCollapsedGrps.delete(k);
        });
      }
      rowChks.forEach((c) => {
        const ck = c.getAttribute('data-grp-key') || '';
        if (isGrpMatch(ck, gk)) c.checked = nextState;
      });
      updateMultiSelectUI();
    });
  });

  let isDragSelecting = false;
  let dragStartPos = -1;
  let dragTargetState = true;
  let dragInitStates = [];
  let dragMoved = false;
  let suppressNextChkClick = false;

  const chkCells = Array.from(root.querySelectorAll('.msp-chk-cell'));
  chkCells.forEach((cell, pos) => {
    cell.addEventListener('mousedown', (e) => {
      if (e.button !== 0 || e.shiftKey) return;
      isDragSelecting = true;
      dragStartPos = pos;
      dragTargetState = !rowChks[pos]?.checked;
      dragInitStates = rowChks.map((c) => c.checked);
      dragMoved = false;
      suppressNextChkClick = false;
    });
    cell.addEventListener('mouseenter', () => {
      if (!isDragSelecting || dragStartPos < 0) return;
      dragMoved = true;
      const minP = Math.min(dragStartPos, pos);
      const maxP = Math.max(dragStartPos, pos);
      rowChks.forEach((c, idx) => {
        c.checked = idx >= minP && idx <= maxP ? dragTargetState : dragInitStates[idx];
      });
      updateMultiSelectUI();
    });
  });

  window.addEventListener('mouseup', () => {
    if (!isDragSelecting) return;
    if (dragMoved) {
      suppressNextChkClick = true;
      lastCheckedIdx = dragStartPos;
      setTimeout(() => { suppressNextChkClick = false; }, 0);
    }
    isDragSelecting = false;
  });

  rowChks.forEach((chk, pos) => {
    chk.addEventListener('click', (e) => {
      if (suppressNextChkClick) {
        e.preventDefault();
        return;
      }
      if (e.shiftKey && lastCheckedIdx >= 0 && lastCheckedIdx !== pos) {
        const minP = Math.min(lastCheckedIdx, pos);
        const maxP = Math.max(lastCheckedIdx, pos);
        for (let k = minP; k <= maxP; k++) {
          rowChks[k].checked = chk.checked;
        }
      }
      if (!chk.checked) {
        const ck = chk.getAttribute('data-grp-key') || '';
        Array.from(checkedCollapsedGrps).forEach((gk) => {
          if (isGrpMatch(ck, gk)) checkedCollapsedGrps.delete(gk);
        });
      }
      lastCheckedIdx = pos;
      updateMultiSelectUI();
    });
  });

  checkAllEl?.addEventListener('change', () => {
    const nextState = checkAllEl.checked;
    if (!nextState) checkedCollapsedGrps.clear();
    rowChks.forEach((c) => { c.checked = nextState; });
    updateMultiSelectUI();
  });

  const openScheduleConfirmModal = ({ title = 'Xác nhận xóa', message = '', confirmLabel = 'Xóa', onConfirm }) => {
    document.getElementById('hscl-sch-confirm-modal')?.remove();
    const dlg = document.createElement('div');
    dlg.id = 'hscl-sch-confirm-modal';
    dlg.className = 'modal-overlay';
    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 420px; width: 92vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem; display: flex; align-items: center; gap: 8px; color: #dc2626;">
            <i class="fa-solid fa-triangle-exclamation"></i>
            <span>${esc(title)}</span>
          </h3>
          <button type="button" class="btn-close-sch-cfm" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <div class="modal-body" style="padding: 16px 18px; font-size: 0.86rem; color: var(--text-main); line-height: 1.5;">
          ${esc(message)}
        </div>
        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
          <button type="button" class="button button-outline button-sm btn-close-sch-cfm">Hủy</button>
          <button type="button" id="btn-sch-cfm-ok" class="button button-primary button-sm" style="background: #dc2626; border-color: #dc2626;">
            <i class="fa-solid fa-trash"></i> ${esc(confirmLabel)}
          </button>
        </div>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-sch-cfm').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });
    dlg.querySelector('#btn-sch-cfm-ok')?.addEventListener('click', () => {
      closeDlg();
      onConfirm?.();
    });
  };

  delSelBtn?.addEventListener('click', () => {
    const selectedRawIndices = getSelectedRawIndices();
    if (!selectedRawIndices.size) return;
    openScheduleConfirmModal({
      title: 'Xác nhận xóa công việc',
      message: `Bạn có chắc chắn muốn xóa ${selectedRawIndices.size} công việc đã chọn khỏi bảng tiến độ? (Có thể bấm "Quay lại" nếu muốn hoàn tác.)`,
      confirmLabel: `Xóa ${selectedRawIndices.size} công việc`,
      onConfirm: () => {
        pushScheduleUndo();
        const curRef = getActiveScheduleRef(mgr);
        const tasks = curRef.tasks;
        const oldOrderIds = tasks.map((t) => t.id);
        const nextTasks = tasks.filter((_, i) => !selectedRawIndices.has(i));
        curRef.setTasks(nextTasks);
        remapPredecessorsAfterMove(nextTasks, oldOrderIds);
        commitScheduleChange(mgr);
        mgr.saveLocal();
        mgr.render();
        mgr.showToast(`Đã xóa ${selectedRawIndices.size} công việc (bấm "Quay lại" nếu muốn hoàn tác).`, 'info');
      },
    });
  });

  const openMoveCopyModal = (mode) => {
    const selectedRawIndices = getSelectedRawIndices();
    if (!selectedRawIndices.size) return;
    const isMove = mode === 'move';
    const curRef = getActiveScheduleRef(mgr);
    const allTasks = curRef.tasks;
    const existingGroupOpts = [];
    const seenGrpKeys = new Set();
    allTasks.forEach((t) => {
      const sec = (t.section || 'B') === 'A' ? 'A' : 'B';
      const parts = String(t.groupTitle || 'CHUNG').split(/\s*›\s*/).filter(Boolean);
      let acc = '';
      parts.forEach((p) => {
        acc = acc ? `${acc} › ${p}` : p;
        const gk = `${sec}|||${acc}`;
        if (!seenGrpKeys.has(gk)) {
          seenGrpKeys.add(gk);
          existingGroupOpts.push({ key: gk, section: sec, title: acc });
        }
      });
    });

    const selectedList = Array.from(selectedRawIndices).sort((a, b) => a - b).map((i) => allTasks[i]).filter(Boolean);
    const hasSubGroups = selectedList.some((t) => String(t.groupTitle || '').includes(' › '));

    document.getElementById('hscl-sch-movecopy-modal')?.remove();
    const dlg = document.createElement('div');
    dlg.id = 'hscl-sch-movecopy-modal';
    dlg.className = 'modal-overlay';
    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 500px; width: 94vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem; display: flex; align-items: center; gap: 8px; color: ${isMove ? '#2563eb' : '#059669'};">
            <i class="fa-solid ${isMove ? 'fa-arrows-up-down-left-right' : 'fa-copy'}"></i>
            <span>${isMove ? 'Di chuyển' : 'Sao chép'} ${selectedList.length} công việc đã chọn</span>
          </h3>
          <button type="button" class="btn-close-sch-mc" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <form id="form-hscl-sch-mc">
          <div class="modal-body" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 12px;">
            <div style="display:flex; gap:14px;">
              <label style="display:flex; align-items:center; gap:6px; cursor:pointer; font-size:0.84rem; font-weight:600;">
                <input type="radio" name="mc-target-mode" value="existing" checked style="accent-color:var(--primary);"> Nhóm có sẵn
              </label>
              <label style="display:flex; align-items:center; gap:6px; cursor:pointer; font-size:0.84rem; font-weight:600;">
                <input type="radio" name="mc-target-mode" value="new" style="accent-color:var(--primary);"> Tạo nhóm mới
              </label>
            </div>
            <div id="mc-existing-wrap">
              <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Chọn nhóm đích</label>
              <select id="mc-existing-sel" style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem;">
                ${existingGroupOpts.map((g) => `<option value="${esc(g.key)}">[${g.section === 'A' ? 'A - VLDV' : 'B - NTCV'}] ${esc(g.title)}</option>`).join('')}
              </select>
            </div>
            <div id="mc-new-wrap" style="display:none; flex-direction:column; gap:10px;">
              <div style="display:grid; grid-template-columns: 1fr 110px; gap:8px;">
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Phần hồ sơ</label>
                  <select id="mc-new-sec" style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem;">
                    <option value="B">B - Nghiệm thu công việc</option>
                    <option value="A">A - Vật liệu đầu vào</option>
                  </select>
                </div>
                <div>
                  <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Mã VT (nếu có)</label>
                  <input type="text" id="mc-new-loc" value="" placeholder="Để trống..." style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
                </div>
              </div>
              <div>
                <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Tên nhóm mới *</label>
                <input type="text" id="mc-new-title" placeholder="VD: Trát tường ngoài / Tháp C..." style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
              </div>
            </div>
            <div>
              <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Vị trí chèn trong nhóm đích</label>
              <select id="mc-insert-pos" style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem;">
                <option value="end">Cuối nhóm đích</option>
                <option value="start">Đầu nhóm đích</option>
              </select>
            </div>
            ${hasSubGroups ? `
              <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-size:0.8rem; color:var(--text-main); padding:6px 10px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-secondary);">
                <input type="checkbox" id="mc-keep-sub" checked style="accent-color:var(--primary);">
                <span>Giữ tên nhóm con (VD: Tháp A, Tháp B) bên trong nhóm đích</span>
              </label>
            ` : ''}
          </div>
          <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" class="button button-outline button-sm btn-close-sch-mc">Hủy</button>
            <button type="submit" class="button button-primary button-sm" style="background: ${isMove ? '#2563eb' : '#059669'}; border-color: ${isMove ? '#2563eb' : '#059669'};">
              <i class="fa-solid ${isMove ? 'fa-arrows-up-down-left-right' : 'fa-copy'}"></i> ${isMove ? 'Di chuyển' : 'Sao chép'}
            </button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-sch-mc').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });

    const exWrap = dlg.querySelector('#mc-existing-wrap');
    const newWrap = dlg.querySelector('#mc-new-wrap');
    dlg.querySelectorAll('input[name="mc-target-mode"]').forEach((r) => {
      r.addEventListener('change', () => {
        const isNew = dlg.querySelector('input[name="mc-target-mode"]:checked')?.value === 'new';
        if (exWrap) exWrap.style.display = isNew ? 'none' : 'block';
        if (newWrap) newWrap.style.display = isNew ? 'flex' : 'none';
      });
    });

    dlg.querySelector('#form-hscl-sch-mc')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const targetMode = dlg.querySelector('input[name="mc-target-mode"]:checked')?.value || 'existing';
      let targetSec = 'B';
      let targetGrpTitle = '';
      let targetLoc = null;
      if (targetMode === 'new') {
        targetSec = dlg.querySelector('#mc-new-sec')?.value === 'A' ? 'A' : 'B';
        targetGrpTitle = dlg.querySelector('#mc-new-title')?.value?.trim() || '';
        const locVal = dlg.querySelector('#mc-new-loc')?.value?.trim() || '';
        targetLoc = locVal;
        if (!targetGrpTitle) {
          mgr.showToast('Vui lòng nhập tên nhóm mới.', 'warning');
          return;
        }
      } else {
        const val = dlg.querySelector('#mc-existing-sel')?.value || '';
        const [sec, ...rest] = val.split('|||');
        targetSec = sec === 'A' ? 'A' : 'B';
        targetGrpTitle = rest.join('|||');
      }
      const insertPos = dlg.querySelector('#mc-insert-pos')?.value || 'end';
      const keepSub = Boolean(dlg.querySelector('#mc-keep-sub')?.checked);

      pushScheduleUndo();
      const oldOrderIds = allTasks.map((t) => t.id);
      const baseTasks = isMove ? allTasks.filter((_, i) => !selectedRawIndices.has(i)) : allTasks.slice();

      const buildMovedGroupTitle = (origTitle) => {
        if (!keepSub) return targetGrpTitle;
        const parts = String(origTitle || '').split(/\s*›\s*/).filter(Boolean);
        if (parts.length > 1) {
          const subSuffix = parts.slice(1).join(' › ');
          if (!targetGrpTitle.endsWith(subSuffix)) return `${targetGrpTitle} › ${subSuffix}`;
        }
        return targetGrpTitle;
      };

      const nowTs = Date.now();
      const idMapClone = new Map();
      const payloadTasks = selectedList.map((src, k) => {
        const nextGrp = buildMovedGroupTitle(src.groupTitle);
        if (isMove) {
          return {
            ...src,
            section: targetSec,
            groupTitle: nextGrp,
            ...(targetLoc !== null ? { locationCode: targetLoc } : {}),
          };
        }
        const newId = `SCH-${nowTs}-${k}-${Math.random().toString(36).slice(2, 6)}`;
        idMapClone.set(src.id, newId);
        return {
          ...JSON.parse(JSON.stringify(src)),
          id: newId,
          section: targetSec,
          groupTitle: nextGrp,
          ...(targetLoc !== null ? { locationCode: targetLoc } : {}),
        };
      });

      // Tìm vị trí chèn trong baseTasks theo nhóm đích
      let insertAt = baseTasks.length;
      const targetKeyPrefix = `${targetSec}|||${targetGrpTitle}`;
      const matchIndices = [];
      baseTasks.forEach((t, idx) => {
        if (isGrpMatch(getTaskGrpKey(t), targetKeyPrefix)) matchIndices.push(idx);
      });
      if (matchIndices.length > 0) {
        insertAt = insertPos === 'start' ? matchIndices[0] : matchIndices[matchIndices.length - 1] + 1;
      }

      const nextTasks = [
        ...baseTasks.slice(0, insertAt),
        ...payloadTasks,
        ...baseTasks.slice(insertAt),
      ];

      if (isMove) {
        remapPredecessorsAfterMove(nextTasks, oldOrderIds);
      } else {
        // Giữ nguyên dep của các task cũ; remap dep nội bộ cho các task mới được sao chép
        const newSttById = new Map();
        nextTasks.forEach((t, i) => newSttById.set(t.id, i + 1));
        payloadTasks.forEach((t) => {
          const deps = parsePredecessors(t.dep);
          if (!deps.length) return;
          const updated = deps.map((d) => {
            const origTargetId = oldOrderIds[d.stt - 1];
            const mappedId = (origTargetId && idMapClone.get(origTargetId)) || origTargetId;
            const nextStt = mappedId ? newSttById.get(mappedId) : null;
            if (!nextStt || nextStt === newSttById.get(t.id)) return null;
            const lagStr = d.lag > 0 ? `+${d.lag}` : d.lag < 0 ? String(d.lag) : '';
            return `${nextStt}${d.type}${lagStr}`;
          }).filter(Boolean);
          t.dep = updated.join(', ');
        });
      }

      curRef.setTasks(nextTasks);
      commitScheduleChange(mgr);
      mgr.saveLocal();
      closeDlg();
      mgr.render();
      mgr.showToast(`Đã ${isMove ? 'di chuyển' : 'sao chép'} ${payloadTasks.length} công việc sang "${targetGrpTitle}"!`, 'success');
    });
  };

  moveSelBtn?.addEventListener('click', () => openMoveCopyModal('move'));
  copySelBtn?.addEventListener('click', () => openMoveCopyModal('copy'));

  root.querySelector('#vba-sch-seed')?.addEventListener('click', () => {
    pushScheduleUndo();
    const curRef = getActiveScheduleRef(mgr);
    curRef.setTasks(SAMPLE_VBA_SCHEDULE_ROWS.map((r, i) => ({ id: `SCH-${Date.now()}-${i}`, ...r })));
    commitScheduleChange(mgr);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast(curRef.isHscl ? 'Đã nạp tiến độ mẫu & tự động đồng bộ DMHS!' : 'Đã nạp tiến độ mẫu!', 'success');
  });

  const openScheduleGroupModal = ({ mode, initialSection = 'B', initialParent = '', initialTitle = '', initialLoc = 'TH', onSubmit }) => {
    document.getElementById('hscl-sch-group-modal')?.remove();
    const isEdit = mode === 'edit';
    const existingParents = Array.from(new Set((getActiveScheduleRef(mgr).tasks || []).map((t) => String(t.groupTitle || '').trim()).filter(Boolean)));
    const dlg = document.createElement('div');
    dlg.id = 'hscl-sch-group-modal';
    dlg.className = 'modal-overlay';
    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 440px; width: 92vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid ${isEdit ? 'fa-pen-to-square' : 'fa-folder-plus'}" style="color: var(--primary);"></i>
            <span>${isEdit ? 'Sửa Nhóm / Phần nhỏ' : 'Thêm Nhóm / Phần nhỏ mới'}</span>
          </h3>
          <button type="button" class="btn-close-sch-grp" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <form id="form-hscl-sch-grp">
          <div class="modal-body" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 12px;">
            <div>
              <label style="display: block; font-size: 0.78rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px;">Thuộc Phần *</label>
              <select id="inp-sch-grp-sec" style="width: 100%; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); color: var(--text-main); font-size: 0.84rem;">
                <option value="A" ${initialSection === 'A' ? 'selected' : ''}>A — Vật liệu đầu vào</option>
                <option value="B" ${initialSection !== 'A' ? 'selected' : ''}>B — Nghiệm thu công việc</option>
              </select>
            </div>
            ${!isEdit ? `
              <div>
                <label style="display: block; font-size: 0.78rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px;">Thuộc nhóm cha (nếu là phần nhỏ bên trong)</label>
                <select id="inp-sch-grp-parent" style="width: 100%; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); color: var(--text-main); font-size: 0.84rem;">
                  <option value="">-- Nhóm gốc cấp 1 --</option>
                  ${existingParents.map((p) => `<option value="${esc(p)}" ${initialParent === p ? 'selected' : ''}>${esc(p)}</option>`).join('')}
                </select>
              </div>
            ` : ''}
            <div>
              <label style="display: block; font-size: 0.78rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px;">Tên Nhóm / Phần nhỏ *</label>
              <input type="text" id="inp-sch-grp-title" value="${esc(initialTitle)}" required placeholder="VD: Tháp A, Phần Móng, Tầng 4-7..." style="width: 100%; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); color: var(--text-main); font-size: 0.85rem; box-sizing: border-box;">
            </div>
            <div>
              <label style="display: block; font-size: 0.78rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 5px;">Mã vị trí viết tắt (VT)</label>
              <input type="text" id="inp-sch-grp-loc" value="${esc(initialLoc)}" placeholder="VD: VL, CP, MG, TH, HT" style="width: 100%; padding: 8px 10px; border: 1px solid var(--border-color); border-radius: 8px; background: var(--bg-card); color: var(--text-main); font-size: 0.85rem; text-transform: uppercase; box-sizing: border-box;">
            </div>
          </div>
          <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" class="button button-outline button-sm btn-close-sch-grp">Hủy</button>
            <button type="submit" class="button button-primary button-sm">
              <i class="fa-solid ${isEdit ? 'fa-floppy-disk' : 'fa-plus'}"></i> ${isEdit ? 'Lưu thay đổi' : 'Thêm nhóm'}
            </button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-sch-grp').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });

    const secEl = dlg.querySelector('#inp-sch-grp-sec');
    const parentEl = dlg.querySelector('#inp-sch-grp-parent');
    const titleEl = dlg.querySelector('#inp-sch-grp-title');
    const locEl = dlg.querySelector('#inp-sch-grp-loc');
    if (!isEdit && secEl && titleEl && locEl) {
      secEl.addEventListener('change', () => {
        const s = secEl.value === 'A' ? 'A' : 'B';
        if (!titleEl.dataset.touched) {
          titleEl.value = s === 'A' ? 'LẤY MẪU VL ĐẦU VÀO' : 'PHẦN THÂN';
        }
        if (!locEl.dataset.touched) {
          locEl.value = s === 'A' ? 'VL' : 'TH';
        }
      });
      titleEl.addEventListener('input', () => { titleEl.dataset.touched = '1'; });
      locEl.addEventListener('input', () => { locEl.dataset.touched = '1'; });
    }
    setTimeout(() => { titleEl?.focus(); titleEl?.select(); }, 20);

    dlg.querySelector('#form-hscl-sch-grp')?.addEventListener('submit', (e) => {
      e.preventDefault();
      const rawTitle = titleEl?.value?.trim() || '';
      if (!rawTitle) return;
      const parentTitle = parentEl?.value?.trim() || '';
      const nextTitle = parentTitle ? `${parentTitle} › ${rawTitle}` : rawTitle;
      const nextSec = secEl?.value === 'A' ? 'A' : 'B';
      const nextLoc = (locEl?.value?.trim() || (nextSec === 'A' ? 'VL' : 'TH')).toUpperCase();
      closeDlg();
      onSubmit({ section: nextSec, title: nextTitle, locationCode: nextLoc });
    });
  };

  root.querySelector('#vba-sch-add-group')?.addEventListener('click', () => {
    openScheduleGroupModal({
      mode: 'add',
      initialSection: 'B',
      initialTitle: 'PHẦN THÂN',
      initialLoc: 'TH',
      onSubmit: ({ section, title, locationCode }) => {
        pushScheduleUndo();
        const tasks = getActiveScheduleRef(mgr).tasks;
        const today = new Date().toISOString().slice(0, 10);
        tasks.push({
          id: `SCH-${Date.now()}`,
          section,
          groupCode: 'I',
          groupTitle: title,
          locationCode,
          docNo: '',
          name: 'Công việc đầu tiên',
          testContent: '',
          dep: '',
          startDate: today,
          days: 1,
          endDate: today,
        });
        commitScheduleChange(mgr);
        mgr.saveLocal();
        mgr.render();
      },
    });
  });

  root.querySelectorAll('.msp-add-subgrp').forEach((btn) => {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      const key = btn.getAttribute('data-grp-key') || '';
      const [sec, parentTitle] = key.split('|||');
      openScheduleGroupModal({
        mode: 'add',
        initialSection: sec || 'B',
        initialParent: parentTitle || '',
        initialTitle: 'Tháp A',
        initialLoc: sec === 'A' ? 'VL' : 'MG',
        onSubmit: ({ section, title, locationCode }) => {
          pushScheduleUndo();
          const tasks = getActiveScheduleRef(mgr).tasks;
          let lastIdx = -1;
          tasks.forEach((t, idx) => {
            if ((t.section || 'B') === sec && (t.groupTitle === parentTitle || String(t.groupTitle || '').startsWith(`${parentTitle} › `))) {
              lastIdx = idx;
            }
          });
          const refTask = lastIdx >= 0 ? tasks[lastIdx] : null;
          const start = refTask?.endDate || new Date().toISOString().slice(0, 10);
          const newTask = {
            id: `SCH-${Date.now()}`,
            section,
            groupCode: 'I',
            groupTitle: title,
            locationCode,
            docNo: '',
            name: 'Công việc đầu tiên',
            testContent: '',
            dep: '',
            startDate: start,
            days: 1,
            endDate: start,
          };
          if (lastIdx >= 0) tasks.splice(lastIdx + 1, 0, newTask);
          else tasks.push(newTask);
          commitScheduleChange(mgr);
          mgr.saveLocal();
          mgr.render();
        },
      });
    });
  });

  root.querySelectorAll('.msp-edit-grp').forEach((btn) => {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      const key = btn.getAttribute('data-grp-key') || '';
      const [oldSec, oldTitle] = key.split('|||');
      const curTasks = getActiveScheduleRef(mgr).tasks;
      const grpTasks = curTasks.filter(
        (t) => (t.section || 'B') === oldSec && (t.groupTitle === oldTitle || String(t.groupTitle || '').startsWith(`${oldTitle} › `))
      );
      const oldLoc = grpTasks[0]?.locationCode || (oldSec === 'A' ? 'VL' : 'TH');
      openScheduleGroupModal({
        mode: 'edit',
        initialSection: oldSec || 'B',
        initialTitle: oldTitle || '',
        initialLoc: oldLoc,
        onSubmit: ({ section: nextSec, title: nextTitle, locationCode: nextLoc }) => {
          pushScheduleUndo();
          getActiveScheduleRef(mgr).tasks.forEach((t) => {
            if ((t.section || 'B') === oldSec) {
              if (t.groupTitle === oldTitle) {
                t.groupTitle = nextTitle;
                t.section = nextSec;
                t.locationCode = nextLoc;
              } else if (String(t.groupTitle || '').startsWith(`${oldTitle} › `)) {
                t.groupTitle = nextTitle + t.groupTitle.slice(oldTitle.length);
                t.section = nextSec;
              }
            }
          });
          commitScheduleChange(mgr);
          mgr.saveLocal();
          mgr.render();
        },
      });
    });
  });

  root.querySelectorAll('.msp-add-to-grp').forEach((btn) => {
    btn.addEventListener('click', (e) => {
      e.stopPropagation();
      pushScheduleUndo();
      const key = btn.getAttribute('data-grp-key') || '';
      const [sec, title] = key.split('|||');
      const tasks = getActiveScheduleRef(mgr).tasks;
      let lastIdx = -1;
      tasks.forEach((t, idx) => {
        if ((t.section || 'B') === sec && (t.groupTitle || 'CHUNG') === title) lastIdx = idx;
      });
      const refTask = lastIdx >= 0 ? tasks[lastIdx] : null;
      const start = refTask?.endDate || new Date().toISOString().slice(0, 10);
      const newTask = {
        id: `SCH-${Date.now()}`,
        section: sec || 'B',
        groupCode: refTask?.groupCode || 'I',
        groupTitle: title || 'PHẦN MÓNG',
        locationCode: refTask?.locationCode || (sec === 'A' ? 'VL' : 'MG'),
        docNo: '',
        name: 'Công việc mới',
        testContent: '',
        dep: '',
        startDate: start,
        days: 1,
        endDate: start,
      };
      if (lastIdx >= 0) tasks.splice(lastIdx + 1, 0, newTask);
      else tasks.push(newTask);
      commitScheduleChange(mgr);
      mgr.saveLocal();
      mgr.render();
    });
  });

  const collectGroupMeta = () => {
    const meta = new Map();
    getActiveScheduleRef(mgr).tasks.forEach((t) => {
      const sec = (t.section || 'B') === 'A' ? 'A' : 'B';
      const parts = String(t.groupTitle || 'CHUNG').split(/\s*›\s*/).filter(Boolean);
      let acc = '';
      parts.forEach((p, d) => {
        acc = acc ? `${acc} › ${p}` : p;
        const key = `${sec}|||${acc}`;
        if (!meta.has(key)) meta.set(key, { depth: d, hasChildren: false });
        if (d < parts.length - 1) meta.get(key).hasChildren = true;
      });
    });
    return meta;
  };

  root.querySelector('#vba-sch-expand-step')?.addEventListener('click', () => {
    if (!mgr.collapsedScheduleGroups) mgr.collapsedScheduleGroups = new Set();
    const meta = collectGroupMeta();
    // Bước 1: Ưu tiên mở các nhóm nhánh (có chứa phần nhỏ con) từ cấp lớn (depth nhỏ) xuống bé
    let minBranchDepth = Infinity;
    meta.forEach((info, k) => {
      if (info.hasChildren && mgr.collapsedScheduleGroups.has(k) && info.depth < minBranchDepth) {
        minBranchDepth = info.depth;
      }
    });
    if (minBranchDepth < Infinity) {
      meta.forEach((info, k) => {
        if (info.hasChildren && info.depth === minBranchDepth) {
          mgr.collapsedScheduleGroups.delete(k);
        }
      });
      mgr.render();
      return;
    }
    // Bước 2: Khi các nhóm nhánh đã mở hết, mở tiếp các nhóm lá chứa công việc chi tiết
    mgr.collapsedScheduleGroups.clear();
    mgr.render();
  });

  root.querySelector('#vba-sch-collapse-step')?.addEventListener('click', () => {
    if (!mgr.collapsedScheduleGroups) mgr.collapsedScheduleGroups = new Set();
    const meta = collectGroupMeta();
    // Bước 1 (ngược lại): Thu gọn toàn bộ nhóm lá chứa công việc chi tiết trước
    let collapsedAnyLeaf = false;
    meta.forEach((info, k) => {
      if (!info.hasChildren && !mgr.collapsedScheduleGroups.has(k)) {
        mgr.collapsedScheduleGroups.add(k);
        collapsedAnyLeaf = true;
      }
    });
    if (collapsedAnyLeaf) {
      mgr.render();
      return;
    }
    // Bước 2: Khi nhóm lá đã đóng hết, thu gọn dần các nhóm nhánh từ sâu về nông
    let maxOpenBranchDepth = -1;
    meta.forEach((info, k) => {
      if (info.hasChildren && !mgr.collapsedScheduleGroups.has(k) && info.depth > maxOpenBranchDepth) {
        maxOpenBranchDepth = info.depth;
      }
    });
    if (maxOpenBranchDepth < 0) return;
    meta.forEach((info, k) => {
      if (info.hasChildren && info.depth === maxOpenBranchDepth) {
        mgr.collapsedScheduleGroups.add(k);
      }
    });
    mgr.render();
  });

  root.querySelectorAll('.msp-toggle-grp').forEach((el) => {
    el.addEventListener('click', () => {
      if (!mgr.collapsedScheduleGroups) mgr.collapsedScheduleGroups = new Set();
      const key = el.getAttribute('data-grp-key');
      if (mgr.collapsedScheduleGroups.has(key)) mgr.collapsedScheduleGroups.delete(key);
      else mgr.collapsedScheduleGroups.add(key);
      mgr.render();
    });
  });

  root.querySelectorAll('.hscl-sch-inp').forEach((inp) => {
    inp.addEventListener('change', () => {
      const idx = Number(inp.getAttribute('data-idx'));
      const field = inp.getAttribute('data-field');
      const task = getActiveScheduleRef(mgr).tasks?.[idx];
      if (!task || !field) return;
      pushScheduleUndo();
      task[field] = field === 'days' ? Math.max(0, Number(inp.value ?? 1)) : inp.value.trim();
      if (task.startDate) {
        task.endDate = task.days === 0 ? task.startDate : addDays(task.startDate, Math.max(0, Number(task.days || 1) - 1));
      }
      commitScheduleChange(mgr);
      mgr.saveLocal();
      mgr.render();
    });
  });

  root.querySelectorAll('.vba-gantt-zoom-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      mgr.ganttZoom = btn.getAttribute('data-zoom') || 'week';
      mgr.render();
    });
  });

  // Giữ header bảng & header Gantt luôn dính ngay dưới tabbar khi cuộn trang xuống
  if (mgr._schStickyScrollCleanup) {
    mgr._schStickyScrollCleanup();
    mgr._schStickyScrollCleanup = null;
  }
  const splitWrapEl = root.querySelector('.msp-split-wrap');
  const theadStickEl = root.querySelector('.msp-table thead');
  const ganttHdrStickEl = root.querySelector('.msp-gantt-header');
  if (splitWrapEl && theadStickEl && ganttHdrStickEl) {
    const updateStickyHeaders = () => {
      if (!document.body.contains(splitWrapEl)) return;
      const tabbarEl = document.querySelector('.hscl-tabbar') || document.querySelector('.top-nav') || document.querySelector('header');
      const stickyTop = tabbarEl ? Math.max(0, tabbarEl.getBoundingClientRect().bottom) : 0;
      const wrapRect = splitWrapEl.getBoundingClientRect();
      const hdrH = theadStickEl.getBoundingClientRect().height || 36;
      if (wrapRect.top < stickyTop && wrapRect.bottom > stickyTop + hdrH + 24) {
        const dy = Math.min(stickyTop - wrapRect.top, wrapRect.height - hdrH);
        theadStickEl.style.transform = `translateY(${dy}px)`;
        theadStickEl.style.position = 'relative';
        theadStickEl.style.zIndex = '20';
        theadStickEl.style.boxShadow = '0 2px 6px rgba(15,23,42,0.08)';
        ganttHdrStickEl.style.transform = `translateY(${dy}px)`;
        ganttHdrStickEl.style.zIndex = '20';
        ganttHdrStickEl.style.boxShadow = '0 2px 6px rgba(15,23,42,0.08)';
      } else {
        theadStickEl.style.transform = '';
        theadStickEl.style.boxShadow = '';
        ganttHdrStickEl.style.transform = '';
        ganttHdrStickEl.style.boxShadow = '';
      }
    };
    window.addEventListener('scroll', updateStickyHeaders, true);
    window.addEventListener('resize', updateStickyHeaders);
    requestAnimationFrame(updateStickyHeaders);
    mgr._schStickyScrollCleanup = () => {
      window.removeEventListener('scroll', updateStickyHeaders, true);
      window.removeEventListener('resize', updateStickyHeaders);
    };
  }

  // Đồng bộ chính xác chiều cao header, từng dòng & vẽ lại SVG đường liên kết theo tọa độ thực tế
  const syncMspGanttGeometry = () => {
    const ganttPane = root.querySelector('.msp-gantt-pane');
    if (ganttPane && ganttPane.clientWidth > 100) {
      const activeZoomMode = mgr.ganttZoom || 'week';
      const curW = Number(ganttPane.querySelector('.msp-gantt-header')?.style.width?.replace('px', '') || 0);
      if (activeZoomMode === 'fit' && Math.abs(ganttPane.clientWidth - curW) > 4 && mgr._fitRerenderedFor !== ganttPane.clientWidth) {
        mgr._lastGanttPaneWidth = ganttPane.clientWidth;
        mgr._fitRerenderedFor = ganttPane.clientWidth;
        mgr.render();
        return;
      }
      mgr._lastGanttPaneWidth = ganttPane.clientWidth;
    }

    const theadEl = root.querySelector('.msp-table thead');
    const ganttHeaderEl = root.querySelector('.msp-gantt-header');
    const ganttBodyEl = root.querySelector('.msp-gantt-body');
    const svgEl = root.querySelector('.msp-gantt-svg');
    const leftRows = Array.from(root.querySelectorAll('.msp-table tbody tr'));
    const rightRows = Array.from(root.querySelectorAll('.msp-gantt-row'));
    if (!theadEl || !ganttHeaderEl || !ganttBodyEl || leftRows.length !== rightRows.length) return;

    const theadH = theadEl.getBoundingClientRect().height;
    if (theadH > 0) ganttHeaderEl.style.height = `${theadH}px`;

    let accTop = 0;
    const realPosByStt = new Map();
    leftRows.forEach((tr, idx) => {
      const h = tr.getBoundingClientRect().height;
      const gRow = rightRows[idx];
      if (gRow && h > 0) {
        gRow.style.top = `${accTop}px`;
        gRow.style.height = `${h}px`;
        const sttStr = gRow.getAttribute('data-task-stt');
        if (sttStr) {
          realPosByStt.set(Number(sttStr), {
            xStart: Number(gRow.getAttribute('data-sx') || 0),
            xEnd: Number(gRow.getAttribute('data-ex') || 0),
            yCenter: accTop + h / 2,
            rowH: h,
            deps: JSON.parse(gRow.getAttribute('data-deps') || '[]'),
            isCritical: gRow.getAttribute('data-critical') === '1',
          });
        }
      }
      accTop += h;
    });
    if (accTop > 0) {
      ganttBodyEl.style.height = `${accTop}px`;
      if (svgEl) {
        svgEl.setAttribute('height', String(Math.ceil(accTop)));
        const paths = [];
        const laneUsage = new Map();
        const allocLaneX = (baseX) => {
          const bucket = Math.round(baseX / 5);
          const count = laneUsage.get(bucket) || 0;
          laneUsage.set(bucket, count + 1);
          const sign = count % 2 === 0 ? 1 : -1;
          const step = Math.ceil(count / 2) * 3;
          return baseX + Math.min(9, step) * sign;
        };
        realPosByStt.forEach((toPos) => {
          (toPos.deps || []).forEach((d) => {
            const fromPos = realPosByStt.get(d.stt);
            if (!fromPos) return;
            const sx = d.type === 'SS' ? fromPos.xStart : fromPos.xEnd;
            const sy = fromPos.yCenter;
            const ex = d.type === 'FF' ? toPos.xEnd : toPos.xStart;
            const ey = toPos.yCenter;
            const color = toPos.isCritical ? '#ef4444' : '#3b82f6';
            let pathD = '';
            if (d.type === 'FF') {
              const turnX = allocLaneX(Math.max(sx, ex) + 6);
              pathD = `M ${sx} ${sy} L ${turnX} ${sy} L ${turnX} ${ey} L ${ex} ${ey}`;
              paths.push(`<path d="${pathD}" fill="none" stroke="${color}" stroke-width="1.2" />`);
              paths.push(`<polygon points="${ex},${ey} ${ex + 5},${ey - 3} ${ex + 5},${ey + 3}" fill="${color}" />`);
            } else if (ey > sy && ex >= sx - 2) {
              // Kiểu MS Project chuẩn: đi ngang từ cạnh phải thanh nguồn rồi đâm thẳng xuống đỉnh thanh đích
              const barTopY = ey - 9;
              const dropX = allocLaneX(Math.max(sx + 4, ex + 5));
              pathD = `M ${sx} ${sy} L ${dropX} ${sy} L ${dropX} ${barTopY}`;
              paths.push(`<path d="${pathD}" fill="none" stroke="${color}" stroke-width="1.2" />`);
              paths.push(`<polygon points="${dropX},${barTopY} ${dropX - 3},${barTopY - 5} ${dropX + 3},${barTopY - 5}" fill="${color}" />`);
            } else if (ex >= sx + 10) {
              const midX = allocLaneX(sx + 6);
              pathD = `M ${sx} ${sy} L ${midX} ${sy} L ${midX} ${ey} L ${ex} ${ey}`;
              paths.push(`<path d="${pathD}" fill="none" stroke="${color}" stroke-width="1.2" />`);
              paths.push(`<polygon points="${ex},${ey} ${ex - 5},${ey - 3} ${ex - 5},${ey + 3}" fill="${color}" />`);
            } else {
              const midY = ey >= sy ? sy + Math.round(fromPos.rowH / 2) : sy - Math.round(fromPos.rowH / 2);
              const outX = allocLaneX(sx + 5);
              const inX = Math.max(1, ex - 7);
              pathD = `M ${sx} ${sy} L ${outX} ${sy} L ${outX} ${midY} L ${inX} ${midY} L ${inX} ${ey} L ${ex} ${ey}`;
              paths.push(`<path d="${pathD}" fill="none" stroke="${color}" stroke-width="1.2" />`);
              paths.push(`<polygon points="${ex},${ey} ${ex - 5},${ey - 3} ${ex - 5},${ey + 3}" fill="${color}" />`);
            }
          });
        });
        svgEl.innerHTML = paths.join('');
      }
    }
  };
  requestAnimationFrame(syncMspGanttGeometry);

  // Kéo chuột trực tiếp trên biểu đồ Gantt để cuộn cả chiều ngang lẫn chiều dọc cùng scrollbar
  const ganttPaneEl = root.querySelector('.msp-gantt-pane');
  if (ganttPaneEl) {
    const findScrollVertContainer = (el) => {
      let cur = el.parentElement;
      while (cur && cur !== document.body && cur !== document.documentElement) {
        const st = window.getComputedStyle(cur);
        if ((st.overflowY === 'auto' || st.overflowY === 'scroll') && cur.scrollHeight > cur.clientHeight + 2) {
          return cur;
        }
        cur = cur.parentElement;
      }
      return null;
    };
    let isPanning = false;
    let panStartX = 0;
    let panStartY = 0;
    let panStartScroll = 0;
    let panStartScrollY = 0;
    let panVertEl = null;
    ganttPaneEl.addEventListener('mousedown', (e) => {
      if (e.button !== 0) return;
      isPanning = true;
      panStartX = e.clientX;
      panStartY = e.clientY;
      panStartScroll = ganttPaneEl.scrollLeft;
      panVertEl = findScrollVertContainer(ganttPaneEl);
      panStartScrollY = panVertEl ? panVertEl.scrollTop : (window.scrollY || document.documentElement.scrollTop || 0);
      ganttPaneEl.classList.add('is-panning');
      e.preventDefault();
    });
    const stopPan = () => {
      if (!isPanning) return;
      isPanning = false;
      ganttPaneEl.classList.remove('is-panning');
    };
    const onPanMove = (e) => {
      if (!isPanning) return;
      if (!document.body.contains(ganttPaneEl)) {
        stopPan();
        window.removeEventListener('mousemove', onPanMove);
        window.removeEventListener('mouseup', stopPan);
        return;
      }
      ganttPaneEl.scrollLeft = panStartScroll - (e.clientX - panStartX);
      const nextY = panStartScrollY - (e.clientY - panStartY);
      if (panVertEl) {
        panVertEl.scrollTop = nextY;
      } else {
        window.scrollTo(window.scrollX || 0, nextY);
      }
    };
    window.addEventListener('mousemove', onPanMove);
    window.addEventListener('mouseup', stopPan);
    ganttPaneEl.addEventListener('wheel', (e) => {
      if (e.shiftKey && Math.abs(e.deltaY) > 0 && ganttPaneEl.scrollWidth > ganttPaneEl.clientWidth) {
        e.preventDefault();
        ganttPaneEl.scrollLeft += e.deltaY;
      }
    }, { passive: false });
  }

  // Kéo thả sắp xếp lại thứ tự các công việc (chỉ kích hoạt khi kéo vào tay nắm đầu dòng)
  let dragFromIdx = null;
  let allowDragRow = null;
  root.querySelectorAll('.msp-task-row').forEach((row) => {
    const handle = row.querySelector('.msp-drag-handle');
    handle?.addEventListener('pointerdown', () => {
      allowDragRow = row;
      row.draggable = true;
    });
    handle?.addEventListener('mousedown', () => {
      allowDragRow = row;
      row.draggable = true;
    });
    row.addEventListener('pointerup', () => {
      row.draggable = false;
      allowDragRow = null;
    });
    row.addEventListener('mouseup', () => {
      row.draggable = false;
      allowDragRow = null;
    });
    row.addEventListener('dragstart', (e) => {
      if (allowDragRow !== row) {
        e.preventDefault();
        row.draggable = false;
        return;
      }
      dragFromIdx = Number(row.getAttribute('data-raw-idx'));
      row.classList.add('is-dragging-row');
      e.dataTransfer.effectAllowed = 'move';
    });
    row.addEventListener('dragend', () => {
      row.draggable = false;
      allowDragRow = null;
      dragFromIdx = null;
      row.classList.remove('is-dragging-row');
      root.querySelectorAll('.msp-task-row').forEach((r) => r.classList.remove('drag-over-row'));
    });
    row.addEventListener('dragover', (e) => {
      e.preventDefault();
      e.dataTransfer.dropEffect = 'move';
      row.classList.add('drag-over-row');
    });
    row.addEventListener('dragleave', () => {
      row.classList.remove('drag-over-row');
    });
    row.addEventListener('drop', (e) => {
      e.preventDefault();
      row.classList.remove('drag-over-row');
      const toIdx = Number(row.getAttribute('data-raw-idx'));
      if (dragFromIdx === null || Number.isNaN(toIdx) || dragFromIdx === toIdx) return;
      pushScheduleUndo();
      const tasks = getActiveScheduleRef(mgr).tasks;
      const oldOrderIds = tasks.map((t) => t.id);
      const [moved] = tasks.splice(dragFromIdx, 1);
      const targetTask = tasks[toIdx > dragFromIdx ? toIdx - 1 : toIdx];
      if (targetTask) {
        moved.section = targetTask.section;
        moved.groupTitle = targetTask.groupTitle;
        moved.locationCode = targetTask.locationCode || moved.locationCode;
      }
      tasks.splice(toIdx, 0, moved);
      remapPredecessorsAfterMove(tasks, oldOrderIds);
      commitScheduleChange(mgr);
      mgr.saveLocal();
      mgr.render();
      mgr.showToast('Đã sắp xếp lại thứ tự công việc & cập nhật phụ thuộc!', 'success');
    });
  });

  root.querySelectorAll('.vba-sch-qc-meta').forEach((btn) => {
    btn.addEventListener('click', () => {
      const idx = Number(btn.getAttribute('data-idx'));
      const task = getActiveScheduleRef(mgr).tasks?.[idx];
      if (!task) return;
      document.getElementById('hscl-sch-qc-modal')?.remove();
      const isMatChecked = typeof task.hasMaterialSample === 'boolean'
        ? task.hasMaterialSample
        : Boolean((task.section || 'B') === 'A' || task.sampleName || task.testContent || task.sampleDate || task.resultDate || task.sampleAccDate);
      const dlg = document.createElement('div');
      dlg.id = 'hscl-sch-qc-modal';
      dlg.className = 'modal-overlay';
      dlg.innerHTML = `
        <div class="modal-container" style="max-width: 560px; width: 94vw;">
          <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
            <div>
              <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-clipboard-check" style="color: var(--primary); margin-right: 6px;"></i>Hồ sơ Nghiệm thu &amp; Lấy mẫu</h3>
              <div style="font-size: 0.76rem; color: var(--text-muted); margin-top: 2px;">${esc(task.name || 'Công việc')} (${fmtDate(task.startDate)} → ${fmtDate(task.endDate)})</div>
            </div>
            <button type="button" class="btn-close-sch-qc" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
          </div>
          <form id="form-hscl-sch-qc">
            <div class="modal-body" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 14px;">
              <div style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 10px; padding: 12px;">
                <div style="font-size: 0.8rem; font-weight: 700; color: var(--text-main); margin-bottom: 8px;"><i class="fa-solid fa-check-double" style="color: #2563eb; margin-right: 5px;"></i>Nghiệm thu công việc</div>
                <div style="display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); gap: 10px;">
                  <div>
                    <label style="display: block; font-size: 0.76rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Ngày yêu cầu nghiệm thu CV</label>
                    <input type="date" id="inp-qc-req-date" value="${esc(task.reqDate || task.endDate || '')}" style="width: 100%; padding: 6px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.82rem; box-sizing: border-box;">
                  </div>
                  <div>
                    <label style="display: block; font-size: 0.76rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Ngày nghiệm thu công việc</label>
                    <input type="date" id="inp-qc-acc-date" value="${esc(task.accDate || task.endDate || '')}" style="width: 100%; padding: 6px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.82rem; box-sizing: border-box;">
                  </div>
                </div>
              </div>

              <div style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 10px; padding: 12px; display: flex; flex-direction: column; gap: 10px;">
                <label style="display: inline-flex; align-items: center; gap: 8px; font-size: 0.82rem; font-weight: 700; color: var(--text-main); cursor: pointer;">
                  <input type="checkbox" id="chk-qc-has-mat" ${isMatChecked ? 'checked' : ''}>
                  <span>Công việc có liên quan đến Vật liệu / Lấy mẫu thí nghiệm</span>
                </label>
                <div id="qc-mat-fields" style="display: ${isMatChecked ? 'flex' : 'none'}; flex-direction: column; gap: 10px;">
                  <div>
                    <label style="display: block; font-size: 0.76rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Loại mẫu / Vật liệu lấy mẫu</label>
                    <input type="text" id="inp-qc-sample-name" value="${esc(task.sampleName || task.testContent || '')}" placeholder="VD: Bê tông thương phẩm M300, Thép D16, Gạch không nung..." style="width: 100%; padding: 7px 9px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.82rem; box-sizing: border-box;">
                  </div>
                  <div style="display: grid; grid-template-columns: repeat(3, minmax(0, 1fr)); gap: 10px;">
                    <div>
                      <label style="display: block; font-size: 0.75rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Ngày lấy mẫu</label>
                      <input type="date" id="inp-qc-sample-date" value="${esc(task.sampleDate || task.startDate || '')}" style="width: 100%; padding: 6px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.8rem; box-sizing: border-box;">
                    </div>
                    <div>
                      <label style="display: block; font-size: 0.75rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Ngày có kết quả</label>
                      <input type="date" id="inp-qc-result-date" value="${esc(task.resultDate || '')}" style="width: 100%; padding: 6px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.8rem; box-sizing: border-box;">
                    </div>
                    <div>
                      <label style="display: block; font-size: 0.75rem; font-weight: 600; color: var(--text-secondary); margin-bottom: 4px;">Ngày nghiệm thu mẫu</label>
                      <input type="date" id="inp-qc-sample-acc-date" value="${esc(task.sampleAccDate || '')}" style="width: 100%; padding: 6px 8px; border: 1px solid var(--border-color); border-radius: 6px; background: var(--bg-card); color: var(--text-main); font-size: 0.8rem; box-sizing: border-box;">
                    </div>
                  </div>
                </div>
              </div>
            </div>
            <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center; gap: 8px;">
              <button type="button" id="btn-qc-del-task" class="button button-outline button-sm" style="color: var(--danger); border-color: #fecaca;">
                <i class="fa-solid fa-trash"></i> Xóa công việc
              </button>
              <div style="display: flex; gap: 8px;">
                <button type="button" class="button button-outline button-sm btn-close-sch-qc">Đóng</button>
                <button type="submit" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu &amp; Đồng bộ DMHS</button>
              </div>
            </div>
          </form>
        </div>
      `;
      document.body.appendChild(dlg);
      const closeDlg = () => dlg.remove();
      dlg.querySelectorAll('.btn-close-sch-qc').forEach((b) => b.addEventListener('click', closeDlg));
      dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });

      dlg.querySelector('#btn-qc-del-task')?.addEventListener('click', () => {
        openScheduleConfirmModal({
          title: 'Xác nhận xóa công việc',
          message: `Bạn có chắc chắn muốn xóa công việc "${task.name || 'Công việc'}" khỏi tiến độ?`,
          confirmLabel: 'Xóa công việc',
          onConfirm: () => {
            pushScheduleUndo();
            const tasks = getActiveScheduleRef(mgr).tasks;
            const oldOrderIds = tasks.map((t) => t.id);
            tasks.splice(idx, 1);
            remapPredecessorsAfterMove(tasks, oldOrderIds);
            commitScheduleChange(mgr);
            mgr.saveLocal();
            closeDlg();
            mgr.render();
            mgr.showToast('Đã xóa công việc (bấm "Quay lại" nếu muốn hoàn tác).', 'info');
          },
        });
      });

      const matChk = dlg.querySelector('#chk-qc-has-mat');
      const matWrap = dlg.querySelector('#qc-mat-fields');
      matChk?.addEventListener('change', () => {
        if (matWrap) matWrap.style.display = matChk.checked ? 'flex' : 'none';
      });

      dlg.querySelector('#form-hscl-sch-qc')?.addEventListener('submit', (e) => {
        e.preventDefault();
        pushScheduleUndo();
        const hasMat = Boolean(matChk?.checked);
        task.reqDate = dlg.querySelector('#inp-qc-req-date')?.value || '';
        task.accDate = dlg.querySelector('#inp-qc-acc-date')?.value || '';
        task.hasMaterialSample = hasMat;
        if (hasMat) {
          task.sampleName = dlg.querySelector('#inp-qc-sample-name')?.value?.trim() || '';
          task.testContent = task.sampleName;
          task.sampleDate = dlg.querySelector('#inp-qc-sample-date')?.value || '';
          task.resultDate = dlg.querySelector('#inp-qc-result-date')?.value || '';
          task.sampleAccDate = dlg.querySelector('#inp-qc-sample-acc-date')?.value || '';
        } else {
          task.sampleName = '';
          task.testContent = '';
          task.sampleDate = '';
          task.resultDate = '';
          task.sampleAccDate = '';
        }
        commitScheduleChange(mgr);
        mgr.saveLocal();
        closeDlg();
        mgr.render();
        mgr.showToast(getActiveScheduleRef(mgr).isHscl ? 'Đã lưu thông tin lấy mẫu & nghiệm thu, tự động đồng bộ DMHS!' : 'Đã lưu thông tin công việc!', 'success');
      });
    });
  });

  root.querySelector('#vba-sch-export-xlsx')?.addEventListener('click', () => exportProjectExcel(mgr));

  const getSchedulePrintConfig = () => {
    const cfg = mgr.getActiveProjectConfig();
    const rawCur = getActiveScheduleRef(mgr).getPrintConfig();
    const cur = rawCur && typeof rawCur === 'object' ? rawCur : {};
    return {
      title: cur.title || (activeRef.isHscl ? 'BẢNG TIẾN ĐỘ THI CÔNG CHI TIẾT' : activeRef.name.toUpperCase()),
      workItem: cur.workItem || '',
      subtitle: cur.subtitle || (cfg.projectName ? `Dự án: ${cfg.projectName}${cfg.location ? ` — ${cfg.location}` : ''}` : ''),
      paperSize: cur.paperSize || 'auto',
      fitOnePage: Boolean(cur.fitOnePage),
      note: cur.note || '',
      signers: Array.isArray(cur.signers) && cur.signers.length > 0
        ? cur.signers.map((s) => {
          const hasOrg = typeof s.company === 'string';
          const looksLikeOrg = !hasOrg && /^(công ty|cty|tnhh|cp|ban qlda|tập đoàn)/i.test(String(s.name || '').trim());
          return {
            company: hasOrg ? s.company : (looksLikeOrg ? (s.name || '') : ''),
            role: s.role || '',
            name: looksLikeOrg ? '' : (s.name || ''),
          };
        })
        : [
          { company: '', role: 'NGƯỜI LẬP TIẾN ĐỘ', name: cfg.signers?.preparerName || '' },
          { company: cfg.supervisionConsultant || '', role: 'TƯ VẤN GIÁM SÁT', name: '' },
          { company: cfg.generalContractor || '', role: 'CHỈ HUY TRƯỞNG / TỔNG THẦU', name: '' },
        ],
    };
  };

  root.querySelector('#vba-sch-print-settings')?.addEventListener('click', () => {
    document.getElementById('hscl-sch-print-settings-modal')?.remove();
    const pCfg = getSchedulePrintConfig();
    const dlg = document.createElement('div');
    dlg.id = 'hscl-sch-print-settings-modal';
    dlg.className = 'modal-overlay';

    const renderSignersRows = () => pCfg.signers.map((s, idx) => `
      <div style="display:grid; grid-template-columns: 1.2fr 1fr 0.9fr 32px; gap:6px; align-items:center;">
        <input type="text" class="sch-prt-sig-company" data-idx="${idx}" value="${esc(s.company || '')}" placeholder="Tên công ty / Đơn vị (hiện ở trên)" style="padding:6px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.8rem;">
        <input type="text" class="sch-prt-sig-role" data-idx="${idx}" value="${esc(s.role)}" placeholder="Chức danh (VD: Chỉ huy trưởng)" style="padding:6px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.8rem;">
        <input type="text" class="sch-prt-sig-name" data-idx="${idx}" value="${esc(s.name)}" placeholder="Họ tên người đại diện" style="padding:6px 8px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.8rem;">
        <button type="button" class="button button-outline button-sm sch-prt-del-sig" data-idx="${idx}" style="padding:5px; color:var(--danger);" title="Xóa thành phần ký">&times;</button>
      </div>
    `).join('');

    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 720px; width: 95vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem;"><i class="fa-solid fa-sliders" style="color: var(--primary); margin-right: 6px;"></i>Cài đặt Tiêu đề &amp; Thành phần ký Tiến độ</h3>
          <button type="button" class="btn-close-sch-prt" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <form id="form-hscl-sch-prt">
          <div class="modal-body" style="padding: 16px 18px; display: flex; flex-direction: column; gap: 12px; max-height: 70vh; overflow-y: auto;">
            <div style="display:grid; grid-template-columns: 1fr 140px; gap:10px;">
              <div>
                <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Tiêu đề bảng tiến độ *</label>
                <input type="text" id="inp-sch-prt-title" value="${esc(pCfg.title)}" required style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
              </div>
              <div>
                <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Khổ giấy in</label>
                <select id="inp-sch-prt-paper" style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem;">
                  <option value="auto" ${pCfg.paperSize === 'auto' ? 'selected' : ''}>Tự chọn lúc in (Dọc/Ngang)</option>
                  <option value="A3 landscape" ${pCfg.paperSize === 'A3 landscape' || pCfg.paperSize === 'A3' ? 'selected' : ''}>A3 Ngang</option>
                  <option value="A3 portrait" ${pCfg.paperSize === 'A3 portrait' ? 'selected' : ''}>A3 Dọc</option>
                  <option value="A4 landscape" ${pCfg.paperSize === 'A4 landscape' || pCfg.paperSize === 'A4' ? 'selected' : ''}>A4 Ngang</option>
                  <option value="A4 portrait" ${pCfg.paperSize === 'A4 portrait' ? 'selected' : ''}>A4 Dọc</option>
                </select>
              </div>
            </div>
            <div>
              <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Phụ đề / Tên công trình, địa điểm</label>
              <input type="text" id="inp-sch-prt-sub" value="${esc(pCfg.subtitle)}" placeholder="VD: Dự án: ... — Địa điểm: ..." style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
            </div>
            <div>
              <label style="display:block; font-size:0.76rem; font-weight:600; color:var(--text-secondary); margin-bottom:4px;">Hạng mục</label>
              <input type="text" id="inp-sch-prt-item" value="${esc(pCfg.workItem)}" placeholder="VD: Hạng mục: Kết cấu phần thân / Hoàn thiện căn hộ..." style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.84rem; box-sizing:border-box;">
            </div>
            <label style="display:flex; align-items:center; gap:8px; cursor:pointer; font-size:0.82rem; font-weight:600; color:var(--text-main); padding:6px 10px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-secondary);">
              <input type="checkbox" id="inp-sch-prt-fit1" ${pCfg.fitOnePage ? 'checked' : ''} style="width:15px; height:15px; accent-color:var(--primary); cursor:pointer;">
              <span>In gọn tất cả trong 1 trang (tự động co chiều cao dòng &amp; phần ký vừa khít 1 tờ)</span>
            </label>
            <div style="border-top: 1px dashed var(--border-color); padding-top: 10px;">
              <div style="display:flex; justify-content:space-between; align-items:center; margin-bottom:8px;">
                <label style="font-size:0.8rem; font-weight:700; color:var(--text-main);">Thành phần ký cuối bảng</label>
                <button type="button" id="btn-sch-prt-add-sig" class="button button-outline button-sm" style="padding:3px 8px; font-size:0.74rem;"><i class="fa-solid fa-plus"></i> Thêm thành phần ký</button>
              </div>
              <div id="sch-prt-signers-list" style="display:flex; flex-direction:column; gap:8px;">
                ${renderSignersRows()}
              </div>
            </div>
            <div style="border-top: 1px dashed var(--border-color); padding-top: 10px;">
              <label style="display:block; font-size:0.78rem; font-weight:700; color:var(--text-main); margin-bottom:4px;">Ghi chú (hiển thị dưới bên trái bảng tiến độ khi in)</label>
              <textarea id="inp-sch-prt-note" rows="3" placeholder="VD: - Lưu ý tiến độ bàn giao mặt bằng...&#10;- Đường màu đỏ là đường găng..." style="width:100%; padding:7px 9px; border:1px solid var(--border-color); border-radius:6px; background:var(--bg-card); color:var(--text-main); font-size:0.82rem; box-sizing:border-box; resize:vertical;">${esc(pCfg.note || '')}</textarea>
            </div>
          </div>
          <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
            <button type="button" class="button button-outline button-sm btn-close-sch-prt">Hủy</button>
            <button type="submit" class="button button-primary button-sm"><i class="fa-solid fa-floppy-disk"></i> Lưu cài đặt</button>
          </div>
        </form>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-sch-prt').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });

    const syncSignersFromDom = () => {
      dlg.querySelectorAll('.sch-prt-sig-company').forEach((el) => {
        const i = Number(el.getAttribute('data-idx'));
        if (pCfg.signers[i]) pCfg.signers[i].company = el.value;
      });
      dlg.querySelectorAll('.sch-prt-sig-role').forEach((el) => {
        const i = Number(el.getAttribute('data-idx'));
        if (pCfg.signers[i]) pCfg.signers[i].role = el.value;
      });
      dlg.querySelectorAll('.sch-prt-sig-name').forEach((el) => {
        const i = Number(el.getAttribute('data-idx'));
        if (pCfg.signers[i]) pCfg.signers[i].name = el.value;
      });
    };

    const rebindSignersList = () => {
      const wrap = dlg.querySelector('#sch-prt-signers-list');
      if (!wrap) return;
      wrap.innerHTML = renderSignersRows();
      wrap.querySelectorAll('.sch-prt-del-sig').forEach((b) => {
        b.addEventListener('click', () => {
          syncSignersFromDom();
          pCfg.signers.splice(Number(b.getAttribute('data-idx')), 1);
          rebindSignersList();
        });
      });
    };
    rebindSignersList();

    dlg.querySelector('#btn-sch-prt-add-sig')?.addEventListener('click', () => {
      syncSignersFromDom();
      pCfg.signers.push({ company: '', role: 'ĐƠN VỊ LIÊN QUAN', name: '' });
      rebindSignersList();
    });

    dlg.querySelector('#form-hscl-sch-prt')?.addEventListener('submit', (e) => {
      e.preventDefault();
      syncSignersFromDom();
      getActiveScheduleRef(mgr).setPrintConfig({
        title: dlg.querySelector('#inp-sch-prt-title')?.value?.trim() || 'BẢNG TIẾN ĐỘ THI CÔNG CHI TIẾT',
        workItem: dlg.querySelector('#inp-sch-prt-item')?.value?.trim() || '',
        subtitle: dlg.querySelector('#inp-sch-prt-sub')?.value?.trim() || '',
        paperSize: dlg.querySelector('#inp-sch-prt-paper')?.value || 'auto',
        fitOnePage: Boolean(dlg.querySelector('#inp-sch-prt-fit1')?.checked),
        note: dlg.querySelector('#inp-sch-prt-note')?.value?.trim() || '',
        signers: pCfg.signers.filter((s) => (s.company || '').trim() || s.role.trim() || s.name.trim()),
      });
      mgr.saveLocal();
      closeDlg();
      mgr.showToast('Đã lưu cài đặt tiêu đề & thành phần ký Tiến độ!', 'success');
    });
  });

  root.querySelector('#vba-sch-print')?.addEventListener('click', () => {
    const splitEl = root.querySelector('.msp-split-wrap');
    if (!splitEl) {
      mgr.showToast('Chưa có dữ liệu tiến độ để in.', 'warning');
      return;
    }
    const pCfg = getSchedulePrintConfig();
    const clone = splitEl.cloneNode(true);
    const totalRowCount = clone.querySelectorAll('.msp-table tbody tr').length || 1;
    let PRINT_ROW_H = 22;
    if (pCfg.fitOnePage) {
      const ps = String(pCfg.paperSize || 'auto').toLowerCase();
      const targetPageH = ps.includes('a3') && ps.includes('portrait') ? 1480
        : (ps.includes('a4') && ps.includes('landscape') ? 710 : 1030);
      const hdrCost = 58 + (pCfg.workItem ? 18 : 0) + (pCfg.subtitle ? 16 : 0) + 34;
      const noteLines = pCfg.note ? String(pCfg.note).split(/\r?\n/).length : 0;
      const noteCost = pCfg.note ? Math.min(80, 20 + noteLines * 14) : 0;
      const sigCost = pCfg.signers.length ? 128 : 0;
      const availBodyH = Math.max(200, targetPageH - hdrCost - noteCost - sigCost);
      PRINT_ROW_H = Math.max(12, Math.min(22, Math.floor(availBodyH / totalRowCount)));
    }
    const printFontSize = Math.max(7.2, Math.min(9.5, +(PRINT_ROW_H * 0.44).toFixed(1)));
    const barH = Math.max(6, Math.round(PRINT_ROW_H * 0.54));
    const barTop = Math.round((PRINT_ROW_H - barH) / 2);
    const sumH = Math.max(3, Math.round(PRINT_ROW_H * 0.18));
    const sumTop = Math.round((PRINT_ROW_H - sumH) / 2);
    const diaSize = Math.max(5, Math.round(PRINT_ROW_H * 0.36));
    const diaTop = Math.round((PRINT_ROW_H - diaSize) / 2);

    // Chuyển giá trị input sang text tĩnh gọn đẹp khi in, bỏ cột checkbox/kéo/phụ thuộc/HS/nút thao tác
    clone.querySelectorAll('input').forEach((inp) => {
      const span = document.createElement('span');
      const val = inp.type === 'date' ? fmtDate(inp.value) : inp.value;
      span.textContent = val || '';
      span.style.cssText = inp.getAttribute('data-field') === 'name'
        ? 'font-weight:400; display:block; white-space:normal; word-break:break-word;'
        : 'display:block; text-align:center;';
      inp.replaceWith(span);
    });
    clone.querySelectorAll('.msp-drag-handle, .msp-chk-cell, #msp-check-all, .msp-edit-grp, .msp-add-subgrp, .msp-add-to-grp, .vba-sch-qc-meta').forEach((el) => {
      const td = el.closest('td, th');
      if (el.tagName === 'TD' || el.tagName === 'TH') el.style.display = 'none';
      else if (el.id === 'msp-check-all') { if (td) td.style.display = 'none'; }
      else el.style.display = 'none';
    });
    clone.querySelectorAll('.msp-table thead th').forEach((th, i) => {
      if (i === 0 || i === 1 || i === 7 || i === 8) th.style.display = 'none';
    });
    clone.querySelectorAll('.msp-table tbody tr').forEach((tr) => {
      tr.style.height = `${PRINT_ROW_H}px`;
      const cells = tr.querySelectorAll('td');
      if (cells[0]) cells[0].style.display = 'none';
      if (cells[1]) cells[1].style.display = 'none';
      if (tr.classList.contains('msp-task-row')) {
        if (cells[7]) cells[7].style.display = 'none';
        if (cells[8]) cells[8].style.display = 'none';
      }
      if ((tr.classList.contains('msp-summary-row') || tr.classList.contains('msp-section-row')) && cells[7]) {
        cells[7].style.display = 'none';
      }
    });

    // Đồng bộ tọa độ ngang sang % cho toàn bộ phần Gantt (bao gồm cả div bọc ngoài)
    const ganttWrapInner = clone.querySelector('.msp-gantt-pane > div');
    const ganttHdr = clone.querySelector('.msp-gantt-header');
    const oldGanttW = parseFloat(ganttHdr?.style.width)
      || parseFloat(ganttWrapInner?.style.width)
      || parseFloat(clone.querySelector('.msp-gantt-body')?.style.width)
      || splitEl.querySelector('.msp-gantt-header')?.getBoundingClientRect().width
      || 800;
    const toPct = (pxStr) => {
      const val = parseFloat(pxStr);
      return Number.isNaN(val) || oldGanttW <= 0 ? pxStr : `${((val / oldGanttW) * 100).toFixed(4)}%`;
    };
    if (ganttWrapInner) ganttWrapInner.style.width = '100%';
    if (ganttHdr) ganttHdr.style.width = '100%';
    clone.querySelectorAll('.msp-month-hdr, .msp-day-hdr, .msp-grid-col, .msp-summary-bar, .msp-task-bar').forEach((el) => {
      if (el.style.left) el.style.left = toPct(el.style.left);
      if (el.style.width) el.style.width = toPct(el.style.width);
    });
    clone.querySelectorAll('.msp-milestone-diamond').forEach((el) => {
      if (el.style.left) el.style.left = toPct(el.style.left);
    });

    const monthHdrs = clone.querySelectorAll('.msp-month-hdr');
    if (monthHdrs.length) monthHdrs[monthHdrs.length - 1].style.borderRight = 'none';
    const dayHdrs = clone.querySelectorAll('.msp-day-hdr');
    if (dayHdrs.length && parseFloat(dayHdrs[0].style.left) <= 0.1) dayHdrs[0].style.borderLeft = 'none';
    const ganttRows = clone.querySelectorAll('.msp-gantt-row');
    ganttRows.forEach((gr, idx) => {
      const topY = idx * PRINT_ROW_H;
      gr.style.top = `${topY}px`;
      gr.style.height = `${PRINT_ROW_H}px`;
      gr.style.width = '100%';
    });
    const ganttBody = clone.querySelector('.msp-gantt-body');
    if (ganttBody) {
      const totalH = ganttRows.length * PRINT_ROW_H;
      ganttBody.style.width = '100%';
      ganttBody.style.height = `${totalH}px`;
      const svg = ganttBody.querySelector('.msp-gantt-svg');
      if (svg) {
        svg.style.width = '100%';
        svg.style.height = `${totalH}px`;
        svg.setAttribute('width', '100%');
        svg.setAttribute('height', String(totalH));
      }
    }

    const noteHtml = pCfg.note ? `
      <div class="prt-note" style="margin-top:${pCfg.fitOnePage ? '5px' : '10px'}; text-align:left; font-size:${pCfg.fitOnePage ? '8.5px' : '10px'}; line-height:1.35; color:#1e293b; page-break-inside:avoid;">
        <div style="font-weight:700; margin-bottom:2px;">Ghi chú:</div>
        <div style="white-space:pre-line;">${esc(pCfg.note)}</div>
      </div>
    ` : '';

    const sigGapTop = pCfg.fitOnePage ? 8 : 20;
    const sigBoxH = pCfg.fitOnePage ? 62 : 88;
    const signersHtml = pCfg.signers.length ? `
      <div class="prt-signers" style="display:grid; grid-template-columns: repeat(${pCfg.signers.length}, minmax(0, 1fr)); gap:16px; margin-top:${sigGapTop}px; page-break-inside:avoid; text-align:center;">
        ${pCfg.signers.map((s) => `
          <div>
            ${s.company ? `<div style="font-weight:700; font-size:${pCfg.fitOnePage ? '9.5px' : '10.5px'}; text-transform:uppercase; margin-bottom:2px;">${esc(s.company)}</div>` : ''}
            <div style="font-weight:700; font-size:${pCfg.fitOnePage ? '9.5px' : '10.5px'}; text-transform:uppercase;">${esc(s.role)}</div>
            <div style="height:${sigBoxH}px;"></div>
            <div style="font-weight:700; font-size:${pCfg.fitOnePage ? '9.5px' : '10.5px'};">${esc(s.name)}</div>
          </div>
        `).join('')}
      </div>
    ` : '';

    const psLower = String(pCfg.paperSize || 'auto').toLowerCase();
    const fitTargetH = psLower.includes('a3') && psLower.includes('portrait') ? 1500
      : (psLower.includes('a4') && psLower.includes('landscape') ? 720 : 1040);

    const pageSizeRule = pCfg.paperSize && pCfg.paperSize !== 'auto'
      ? `@page { size: ${pCfg.paperSize}; margin: 0; }`
      : '@page { margin: 0; }';
    const w = window.open('', '_blank', 'width=1200,height=820');
    if (!w) return;
    w.document.write(`<!DOCTYPE html><html><head><meta charset="utf-8"><title></title><style>
      ${pageSizeRule}
      * { font-family: "Segoe UI", Tahoma, "Times New Roman", sans-serif; box-sizing: border-box; }
      body { margin: 0; padding: ${pCfg.fitOnePage ? '5mm' : '10mm'}; color: #0f172a; -webkit-print-color-adjust: exact; print-color-adjust: exact; }
      .prt-hdr { text-align: center; margin-bottom: ${pCfg.fitOnePage ? '5px' : '10px'}; }
      .prt-hdr h1 { margin: 0; font-size: ${pCfg.fitOnePage ? '13.5px' : '16px'}; font-weight: 700; text-transform: uppercase; letter-spacing: 0.01em; }
      .prt-hdr p { margin: 2px 0 0; font-size: ${pCfg.fitOnePage ? '9px' : '10.5px'}; color: #475569; }
      .msp-split-wrap { position: relative; display: flex; width: 100%; overflow: hidden; }
      .msp-grid-pane { flex: 0 0 auto; position: relative; z-index: 2; }
      .msp-gantt-pane { flex: 1 1 auto; min-width: 0; overflow: hidden; position: relative; z-index: 2; }
      .msp-gantt-pane > div { width: 100% !important; }
      .msp-table { border-collapse: collapse; font-size: ${printFontSize}px; width: auto !important; table-layout: auto !important; position: relative; z-index: 1; }
      .msp-table thead, .msp-table thead th, .msp-table tbody tr, .msp-table tbody td { position: static !important; z-index: auto !important; }
      .msp-table th, .msp-table td { border: none; padding: 0 4px; box-sizing: border-box; vertical-align: middle; }
      .msp-table th:nth-child(3), .msp-table td:nth-child(3) { width: 28px !important; min-width: 28px !important; max-width: 32px !important; text-align: center; }
      .msp-table th:nth-child(4), .msp-table td:nth-child(4) { width: auto !important; min-width: 185px !important; max-width: 255px !important; }
      .msp-table th:nth-child(5), .msp-table td:nth-child(5) { width: 32px !important; min-width: 32px !important; max-width: 36px !important; text-align: center; }
      .msp-table th:nth-child(6), .msp-table td:nth-child(6),
      .msp-table th:nth-child(7), .msp-table td:nth-child(7) { width: 56px !important; min-width: 56px !important; max-width: 56px !important; text-align: center; }
      .msp-table td, .msp-table td span, .msp-table td div { font-size: ${printFontSize}px !important; line-height: 1.15; }
      .msp-table tbody tr { height: ${PRINT_ROW_H}px; }
      .msp-table tbody td { height: ${PRINT_ROW_H}px; white-space: nowrap; overflow: hidden; text-overflow: ellipsis; }
      .msp-table tbody td:nth-child(4) { height: auto; min-height: ${PRINT_ROW_H}px; padding-top: 2px; padding-bottom: 2px; white-space: normal !important; overflow: visible !important; text-overflow: clip !important; word-break: break-word; }
      .msp-table tbody td:nth-child(4) * { white-space: normal !important; overflow: visible !important; text-overflow: clip !important; word-break: break-word; }
      .msp-table thead th { background: #f1f5f9; font-weight: 700; text-transform: uppercase; font-size: 9px; height: 34px !important; }
      .msp-gantt-header { position: relative; width: 100% !important; height: 34px !important; background: #f1f5f9; }
      .msp-month-hdr { position: absolute; top: 0; height: 17px; font-size: 9px; font-weight: 700; display: flex; align-items: center; justify-content: center; box-sizing: border-box; white-space: nowrap; overflow: hidden; }
      .msp-day-hdr { position: absolute; top: 17px; bottom: 0; font-size: 8px; font-weight: 600; display: flex; align-items: center; justify-content: center; white-space: nowrap; overflow: hidden; }
      .msp-gantt-body { position: relative; width: 100% !important; }
      .msp-grid-col { position: absolute; top: 0; bottom: 0; }
      .msp-gantt-row { position: absolute; left: 0; width: 100% !important; height: ${PRINT_ROW_H}px !important; box-sizing: border-box; }
      .msp-summary-bar { position: absolute; top: ${sumTop}px; height: ${sumH}px; background: #1e293b; }
      .msp-task-bar { position: absolute; top: ${barTop}px; height: ${barH}px; border-radius: 2px; background: #3b82f6; }
      .msp-task-bar.critical { background: #ef4444; }
      .msp-milestone-diamond { position: absolute; top: ${diaTop}px; width: ${diaSize}px; height: ${diaSize}px; background: #0f172a; transform: rotate(45deg); }
    </style></head><body>
      <div class="prt-hdr">
        <h1>${esc(pCfg.title)}</h1>
        ${pCfg.subtitle ? `<p>${esc(pCfg.subtitle)}</p>` : ''}
        ${pCfg.workItem ? `<div style="font-size:${pCfg.fitOnePage ? '11px' : '12.5px'}; font-weight:700; margin-top:3px; color:#1e293b;">${esc(pCfg.workItem)}</div>` : ''}
      </div>
      ${clone.outerHTML}
      ${noteHtml}
      ${signersHtml}
      <script>
        (function syncPrintLayout() {
          var thead = document.querySelector('.msp-table thead');
          var gHdr = document.querySelector('.msp-gantt-header');
          var gBody = document.querySelector('.msp-gantt-body');
          var svg = document.querySelector('.msp-gantt-svg');
          var leftRows = Array.prototype.slice.call(document.querySelectorAll('.msp-table tbody tr'));
          var rightRows = Array.prototype.slice.call(document.querySelectorAll('.msp-gantt-row'));
          if (thead && gHdr) {
            var thH = thead.getBoundingClientRect().height;
            if (thH > 0) gHdr.style.height = thH + 'px';
          }
          var accTop = 0;
          var posByStt = {};
          for (var i = 0; i < leftRows.length; i++) {
            var h = leftRows[i].getBoundingClientRect().height || ${PRINT_ROW_H};
            var gr = rightRows[i];
            if (gr) {
              gr.style.top = accTop + 'px';
              gr.style.height = h + 'px';
              var tBar = gr.querySelector('.msp-task-bar');
              if (tBar) tBar.style.top = Math.max(2, Math.round((h - ${barH}) / 2)) + 'px';
              var sBar = gr.querySelector('.msp-summary-bar');
              if (sBar) sBar.style.top = Math.max(2, Math.round((h - ${sumH}) / 2)) + 'px';
              var dBar = gr.querySelector('.msp-milestone-diamond');
              if (dBar) dBar.style.top = Math.max(2, Math.round((h - ${diaSize}) / 2)) + 'px';
              var stt = gr.getAttribute('data-task-stt');
              if (stt) {
                posByStt[Number(stt)] = {
                  xStart: Number(gr.getAttribute('data-sx') || 0),
                  xEnd: Number(gr.getAttribute('data-ex') || 0),
                  yCenter: accTop + h / 2,
                  rowH: h,
                  deps: JSON.parse(gr.getAttribute('data-deps') || '[]'),
                  isCritical: gr.getAttribute('data-critical') === '1'
                };
              }
            }
            accTop += h;
          }
          if (gBody && accTop > 0) {
            gBody.style.height = accTop + 'px';
            if (svg) {
              svg.style.height = accTop + 'px';
              svg.setAttribute('height', String(Math.ceil(accTop)));
              svg.setAttribute('viewBox', '0 0 ${oldGanttW} ' + accTop);
              svg.setAttribute('preserveAspectRatio', 'none');
              var paths = [];
              var laneUsage = {};
              var allocLaneX = function(baseX) {
                var bucket = Math.round(baseX / 5);
                var count = laneUsage[bucket] || 0;
                laneUsage[bucket] = count + 1;
                var sign = count % 2 === 0 ? 1 : -1;
                var step = Math.ceil(count / 2) * 3;
                return baseX + Math.min(9, step) * sign;
              };
              Object.keys(posByStt).forEach(function(k) {
                var toPos = posByStt[k];
                (toPos.deps || []).forEach(function(d) {
                  var fromPos = posByStt[d.stt];
                  if (!fromPos) return;
                  var sx = d.type === 'SS' ? fromPos.xStart : fromPos.xEnd;
                  var sy = fromPos.yCenter;
                  var ex = d.type === 'FF' ? toPos.xEnd : toPos.xStart;
                  var ey = toPos.yCenter;
                  var color = toPos.isCritical ? '#ef4444' : '#3b82f6';
                  var pathD = '';
                  if (d.type === 'FF') {
                    var turnX = allocLaneX(Math.max(sx, ex) + 6);
                    pathD = 'M ' + sx + ' ' + sy + ' L ' + turnX + ' ' + sy + ' L ' + turnX + ' ' + ey + ' L ' + ex + ' ' + ey;
                    paths.push('<path d="' + pathD + '" fill="none" stroke="' + color + '" stroke-width="0.65" vector-effect="non-scaling-stroke" />');
                    paths.push('<polygon points="' + ex + ',' + ey + ' ' + (ex + 5) + ',' + (ey - 3) + ' ' + (ex + 5) + ',' + (ey + 3) + '" fill="' + color + '" />');
                  } else if (ey > sy && ex >= sx - 2) {
                    var barTopY = ey - ${Math.round(barH / 2)};
                    var dropX = allocLaneX(Math.max(sx + 4, ex + 5));
                    pathD = 'M ' + sx + ' ' + sy + ' L ' + dropX + ' ' + sy + ' L ' + dropX + ' ' + barTopY;
                    paths.push('<path d="' + pathD + '" fill="none" stroke="' + color + '" stroke-width="0.65" vector-effect="non-scaling-stroke" />');
                    paths.push('<polygon points="' + dropX + ',' + barTopY + ' ' + (dropX - 3) + ',' + (barTopY - 4) + ' ' + (dropX + 3) + ',' + (barTopY - 4) + '" fill="' + color + '" />');
                  } else if (ex >= sx + 10) {
                    var midX = allocLaneX(sx + 6);
                    pathD = 'M ' + sx + ' ' + sy + ' L ' + midX + ' ' + sy + ' L ' + midX + ' ' + ey + ' L ' + ex + ' ' + ey;
                    paths.push('<path d="' + pathD + '" fill="none" stroke="' + color + '" stroke-width="0.65" vector-effect="non-scaling-stroke" />');
                    paths.push('<polygon points="' + ex + ',' + ey + ' ' + (ex - 5) + ',' + (ey - 3) + ' ' + (ex - 5) + ',' + (ey + 3) + '" fill="' + color + '" />');
                  } else {
                    var midY = ey >= sy ? sy + Math.round(fromPos.rowH / 2) : sy - Math.round(fromPos.rowH / 2);
                    var outX = allocLaneX(sx + 5);
                    var inX = Math.max(1, ex - 7);
                    pathD = 'M ' + sx + ' ' + sy + ' L ' + outX + ' ' + sy + ' L ' + outX + ' ' + midY + ' L ' + inX + ' ' + midY + ' L ' + inX + ' ' + ey + ' L ' + ex + ' ' + ey;
                    paths.push('<path d="' + pathD + '" fill="none" stroke="' + color + '" stroke-width="0.65" vector-effect="non-scaling-stroke" />');
                    paths.push('<polygon points="' + ex + ',' + ey + ' ' + (ex - 5) + ',' + (ey - 3) + ' ' + (ex - 5) + ',' + (ey + 3) + '" fill="' + color + '" />');
                  }
                });
              });
              svg.innerHTML = paths.join('');
            }
          }
          var gridPane = document.querySelector('.msp-grid-pane');
          if (gridPane) {
            var gpr = gridPane.getBoundingClientRect();
            var gw = gpr.width;
            var gh = gpr.height;
            var thR = thead ? thead.getBoundingClientRect() : null;
            var theadBottom = thR ? +(thR.bottom - gpr.top).toFixed(2) : 34;
            var lLines = [];
            lLines.push('<line x1="0" y1="0.22" x2="' + gw.toFixed(2) + '" y2="0.22" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            lLines.push('<line x1="0.22" y1="0" x2="0.22" y2="' + gh.toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            lLines.push('<line x1="' + gw.toFixed(2) + '" y1="0" x2="' + gw.toFixed(2) + '" y2="' + gh.toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            lLines.push('<line x1="0" y1="' + (gh - 0.22).toFixed(2) + '" x2="' + gw.toFixed(2) + '" y2="' + (gh - 0.22).toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            lLines.push('<line x1="0" y1="' + theadBottom + '" x2="' + gw.toFixed(2) + '" y2="' + theadBottom + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            var visThs = Array.prototype.slice.call(document.querySelectorAll('.msp-table thead th')).filter(function(el) {
              return el.style.display !== 'none' && el.getBoundingClientRect().width > 0;
            });
            for (var c = 1; c < visThs.length; c++) {
              var cx = +(visThs[c].getBoundingClientRect().left - gpr.left).toFixed(2);
              lLines.push('<line x1="' + cx + '" y1="0" x2="' + cx + '" y2="' + gh.toFixed(2) + '" stroke="#64748b" stroke-width="0.36" vector-effect="non-scaling-stroke" />');
            }
            for (var r = 0; r < leftRows.length - 1; r++) {
              var ry = +(leftRows[r].getBoundingClientRect().bottom - gpr.top).toFixed(2);
              lLines.push('<line x1="0" y1="' + ry + '" x2="' + gw.toFixed(2) + '" y2="' + ry + '" stroke="#64748b" stroke-width="0.32" vector-effect="non-scaling-stroke" />');
            }
            var leftSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
            leftSvg.setAttribute('viewBox', '0 0 ' + gw.toFixed(2) + ' ' + gh.toFixed(2));
            leftSvg.setAttribute('preserveAspectRatio', 'none');
            leftSvg.style.cssText = 'position:absolute; top:0; left:0; width:100%; height:100%; pointer-events:none; z-index:99;';
            leftSvg.innerHTML = lLines.join('');
            gridPane.appendChild(leftSvg);
          }
          if (gHdr) {
            var hdrH = gHdr.getBoundingClientRect().height || 34;
            var firstM = gHdr.querySelector('.msp-month-hdr');
            var mBot = firstM ? +(firstM.getBoundingClientRect().bottom - gHdr.getBoundingClientRect().top).toFixed(2) : +(hdrH / 2).toFixed(2);
            var hLines = [];
            hLines.push('<line x1="0" y1="0.22" x2="${oldGanttW}" y2="0.22" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            hLines.push('<line x1="0" y1="' + (hdrH - 0.22).toFixed(2) + '" x2="${oldGanttW}" y2="' + (hdrH - 0.22).toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            hLines.push('<line x1="0" y1="' + mBot + '" x2="${oldGanttW}" y2="' + mBot + '" stroke="#475569" stroke-width="0.38" vector-effect="non-scaling-stroke" />');
            hLines.push('<line x1="' + (${oldGanttW} - 0.22) + '" y1="0" x2="' + (${oldGanttW} - 0.22) + '" y2="' + hdrH.toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            var mHdrs = gHdr.querySelectorAll('.msp-month-hdr');
            for (var m = 0; m < mHdrs.length - 1; m++) {
              var mRight = ((parseFloat(mHdrs[m].style.left || 0) + parseFloat(mHdrs[m].style.width || 0)) / 100) * ${oldGanttW};
              hLines.push('<line x1="' + mRight.toFixed(2) + '" y1="0" x2="' + mRight.toFixed(2) + '" y2="' + mBot + '" stroke="#475569" stroke-width="0.38" vector-effect="non-scaling-stroke" />');
            }
            gHdr.querySelectorAll('.msp-day-hdr').forEach(function(dh) {
              var dLeftPct = parseFloat(dh.style.left || 0);
              if (dLeftPct > 0.05) {
                var dx = (dLeftPct / 100) * ${oldGanttW};
                hLines.push('<line x1="' + dx.toFixed(2) + '" y1="' + mBot + '" x2="' + dx.toFixed(2) + '" y2="' + hdrH.toFixed(2) + '" stroke="#475569" stroke-width="0.36" vector-effect="non-scaling-stroke" />');
              }
            });
            var hdrSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
            hdrSvg.setAttribute('viewBox', '0 0 ${oldGanttW} ' + hdrH.toFixed(2));
            hdrSvg.setAttribute('preserveAspectRatio', 'none');
            hdrSvg.style.cssText = 'position:absolute; top:0; left:0; width:100%; height:100%; pointer-events:none; z-index:4;';
            hdrSvg.innerHTML = hLines.join('');
            gHdr.appendChild(hdrSvg);
          }
          if (gBody && accTop > 0) {
            var bLines = [];
            gBody.querySelectorAll('.msp-grid-col').forEach(function(gc) {
              var gLeftPct = parseFloat(gc.style.left || 0);
              if (gLeftPct <= 0.05) return;
              var gx = ((gLeftPct / 100) * ${oldGanttW}).toFixed(2);
              if (gc.classList.contains('week-start')) {
                bLines.push('<line x1="' + gx + '" y1="0" x2="' + gx + '" y2="' + accTop.toFixed(2) + '" stroke="#94a3b8" stroke-width="0.3" vector-effect="non-scaling-stroke" />');
              } else {
                bLines.push('<line x1="' + gx + '" y1="0" x2="' + gx + '" y2="' + accTop.toFixed(2) + '" stroke="#cbd5e1" stroke-width="0.22" stroke-dasharray="1.5,1.5" vector-effect="non-scaling-stroke" />');
              }
            });
            var rowAcc = 0;
            for (var r2 = 0; r2 < leftRows.length - 1; r2++) {
              rowAcc += leftRows[r2].getBoundingClientRect().height || ${PRINT_ROW_H};
              bLines.push('<line x1="0" y1="' + rowAcc.toFixed(2) + '" x2="${oldGanttW}" y2="' + rowAcc.toFixed(2) + '" stroke="#cbd5e1" stroke-width="0.22" vector-effect="non-scaling-stroke" />');
            }
            bLines.push('<line x1="' + (${oldGanttW} - 0.22) + '" y1="0" x2="' + (${oldGanttW} - 0.22) + '" y2="' + accTop.toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            bLines.push('<line x1="0" y1="' + (accTop - 0.22).toFixed(2) + '" x2="${oldGanttW}" y2="' + (accTop - 0.22).toFixed(2) + '" stroke="#475569" stroke-width="0.42" vector-effect="non-scaling-stroke" />');
            var bgSvg = document.createElementNS('http://www.w3.org/2000/svg', 'svg');
            bgSvg.setAttribute('viewBox', '0 0 ${oldGanttW} ' + accTop.toFixed(2));
            bgSvg.setAttribute('preserveAspectRatio', 'none');
            bgSvg.style.cssText = 'position:absolute; top:0; left:0; width:100%; height:100%; pointer-events:none; z-index:1;';
            bgSvg.innerHTML = bLines.join('');
            gBody.appendChild(bgSvg);
          }
          if (${pCfg.fitOnePage ? 'true' : 'false'}) {
            var totalDocH = document.body.scrollHeight;
            if (totalDocH > ${fitTargetH}) {
              document.body.style.zoom = (${fitTargetH} / totalDocH).toFixed(3);
            }
          }
        })();
      </script>
    </body></html>`);
    w.document.close();
    w.focus();
    setTimeout(() => w.print(), 300);
  });

  root.querySelector('#vba-sch-import')?.addEventListener('click', () => {
    root.querySelector('#vba-sch-import-inp')?.click();
  });

  const parseMsProjectXmlText = (xmlText) => {
    const doc = new DOMParser().parseFromString(xmlText, 'text/xml');
    if (doc.querySelector('parsererror')) {
      throw new Error('File XML không hợp lệ.');
    }
    const taskEls = Array.from(doc.getElementsByTagName('Task'));
    const getTag = (el, tag) => el.getElementsByTagName(tag)[0]?.textContent?.trim() || '';
    const parseIsoDurDays = (durStr, startIso, endIso, isMilestone) => {
      if (isMilestone) return 0;
      const mH = String(durStr || '').match(/PT(\d+)H/i);
      if (mH) return Math.max(1, Math.round(Number(mH[1]) / 8));
      const mD = String(durStr || '').match(/P(\d+)D/i);
      if (mD) return Math.max(0, Number(mD[1]));
      if (startIso && endIso) return Math.max(1, diffDays(startIso, endIso) + 1);
      return 1;
    };

    const rawItems = [];
    const outlineStack = new Map();
    const isMatKw = (str) => /vật liệu|vl đầu vào|lấy mẫu|thí nghiệm|cấp phối|vldv/i.test(String(str || ''));

    taskEls.forEach((el) => {
      const uid = getTag(el, 'UID');
      const outlineLevel = Number(getTag(el, 'OutlineLevel') || 0);
      const name = fixVietnameseFont(getTag(el, 'Name'));
      if (!name || uid === '0' || outlineLevel === 0) return;

      const isSummary = getTag(el, 'Summary') === '1';
      if (isSummary) {
        outlineStack.set(outlineLevel, name);
        Array.from(outlineStack.keys()).forEach((lvl) => {
          if (lvl > outlineLevel) outlineStack.delete(lvl);
        });
        return;
      }

      const grpParts = Array.from(outlineStack.entries())
        .filter(([lvl]) => lvl >= 2 && lvl < outlineLevel)
        .sort((a, b) => a[0] - b[0])
        .map(([, title]) => title);
      const curGroupTitle = grpParts.length
        ? grpParts.join(' › ')
        : (outlineLevel === 2 ? name : (outlineStack.get(1) || 'PHẦN MÓNG'));
      const curSection = isMatKw(curGroupTitle) || isMatKw(name) ? 'A' : 'B';

      const startIso = (getTag(el, 'Start') || '').slice(0, 10) || new Date().toISOString().slice(0, 10);
      const endIso = (getTag(el, 'Finish') || '').slice(0, 10) || startIso;
      const isMilestone = getTag(el, 'Milestone') === '1';
      const days = parseIsoDurDays(getTag(el, 'Duration'), startIso, endIso, isMilestone);
      const sec = curSection;

      const predLinks = Array.from(el.getElementsByTagName('PredecessorLink')).map((pEl) => {
        const predUid = getTag(pEl, 'PredecessorUID');
        const typeNum = Number(getTag(pEl, 'Type') || 1);
        const typeMap = { 0: 'FF', 1: 'FS', 2: 'SF', 3: 'SS' };
        const lagTenthsMin = Number(getTag(pEl, 'LinkLag') || 0);
        const lagDays = Math.round(lagTenthsMin / 4800);
        return { predUid, type: typeMap[typeNum] || 'FS', lagDays };
      }).filter((p) => p.predUid);

      rawItems.push({
        uid,
        id: `SCH-${Date.now()}-${rawItems.length}`,
        section: sec,
        groupCode: 'I',
        groupTitle: curGroupTitle,
        locationCode: '',
        docNo: '',
        name,
        testContent: fixVietnameseFont(getTag(el, 'Notes') || ''),
        startDate: startIso,
        days,
        endDate: days === 0 ? startIso : endIso,
        predLinks,
        dep: '',
      });
    });

    const sttByUid = new Map(rawItems.map((it, idx) => [it.uid, idx + 1]));
    rawItems.forEach((it) => {
      it.dep = (it.predLinks || []).map((p) => {
        const stt = sttByUid.get(p.predUid);
        if (!stt) return null;
        const lagStr = p.lagDays > 0 ? `+${p.lagDays}` : p.lagDays < 0 ? String(p.lagDays) : '';
        return `${stt}${p.type}${lagStr}`;
      }).filter(Boolean).join(', ');
      delete it.predLinks;
      delete it.uid;
    });
    return rawItems;
  };

  const showMppBinaryGuideModal = (fileName) => {
    document.getElementById('hscl-mpp-guide-modal')?.remove();
    const dlg = document.createElement('div');
    dlg.id = 'hscl-mpp-guide-modal';
    dlg.className = 'modal-overlay';
    dlg.innerHTML = `
      <div class="modal-container" style="max-width: 520px; width: 92vw;">
        <div class="modal-header" style="padding: 13px 18px; border-bottom: 1px solid var(--border-color); display: flex; justify-content: space-between; align-items: center;">
          <h3 style="margin: 0; font-size: 0.96rem; display: flex; align-items: center; gap: 8px;">
            <i class="fa-solid fa-file-circle-exclamation" style="color: #d97706;"></i>
            <span>Hướng dẫn nạp file MS Project (.mpp)</span>
          </h3>
          <button type="button" class="btn-close-mpp-guide" style="background: none; border: none; font-size: 1.35rem; cursor: pointer; color: var(--text-muted);">&times;</button>
        </div>
        <div class="modal-body" style="padding: 16px 18px; font-size: 0.84rem; color: var(--text-main); line-height: 1.55; display: flex; flex-direction: column; gap: 10px;">
          <div>File <strong>${esc(fileName)}</strong> là định dạng nhị phân độc quyền <code>.mpp</code> của Microsoft Project (trình duyệt web tĩnh không thể giải mã trực tiếp mà không có máy chủ Microsoft Project).</div>
          <div style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 8px; padding: 10px 12px;">
            <div style="font-weight: 700; color: var(--primary); margin-bottom: 4px;">Cách 1 (Khuyên dùng — giữ đầy đủ Nhóm, Ngày &amp; Phụ thuộc):</div>
            <div>Mở file trong Microsoft Project → chọn <strong>File → Save As →</strong> đổi Save as type thành <strong><code>XML Format (*.xml)</code></strong> → sau đó bấm lại <strong>Nhập Excel / Project</strong> để chọn file <code>.xml</code>.</div>
          </div>
          <div style="background: var(--bg-card-subtle); border: 1px solid var(--border-color); border-radius: 8px; padding: 10px 12px;">
            <div style="font-weight: 700; color: #059669; margin-bottom: 4px;">Cách 2 (Xuất sang Excel):</div>
            <div>Mở file trong Microsoft Project → chọn <strong>File → Save As → <code>Excel Workbook (*.xlsx)</code></strong> (hoặc xuất bảng có cột Name, Duration, Start, Finish, Predecessors) rồi nạp lại vào đây.</div>
          </div>
        </div>
        <div class="modal-footer" style="padding: 12px 18px; border-top: 1px solid var(--border-color); display: flex; justify-content: flex-end; gap: 8px;">
          <button type="button" class="button button-primary btn-sm btn-close-mpp-guide">Đã hiểu</button>
        </div>
      </div>
    `;
    document.body.appendChild(dlg);
    const closeDlg = () => dlg.remove();
    dlg.querySelectorAll('.btn-close-mpp-guide').forEach((b) => b.addEventListener('click', closeDlg));
    dlg.addEventListener('click', (e) => { if (e.target === dlg) closeDlg(); });
  };

  root.querySelector('#vba-sch-import-inp')?.addEventListener('change', async (e) => {
    const file = e.target.files?.[0];
    e.target.value = '';
    if (!file) return;
    try {
      const buf = await file.arrayBuffer();
      const bytes = new Uint8Array(buf);
      const isOle2Mpp = bytes.length >= 4 && bytes[0] === 0xD0 && bytes[1] === 0xCF && bytes[2] === 0x11 && bytes[3] === 0xE0;
      const lowerName = file.name.toLowerCase();

      if (lowerName.endsWith('.mpp') && isOle2Mpp) {
        showMppBinaryGuideModal(file.name);
        return;
      }

      if (lowerName.endsWith('.xml') || (!isOle2Mpp && lowerName.endsWith('.mpp'))) {
        const text = decodeProjectFileText(buf);
        if (text.includes('<Project') && text.includes('<Task')) {
          const importedXml = parseMsProjectXmlText(text);
          if (!importedXml.length) {
            mgr.showToast('Không tìm thấy công việc hợp lệ trong file MS Project XML.', 'warning');
            return;
          }
          pushScheduleUndo();
          const curRef = getActiveScheduleRef(mgr);
          curRef.setTasks(importedXml);
          commitScheduleChange(mgr);
          mgr.saveLocal();
          mgr.render();
          mgr.showToast(curRef.isHscl ? `Đã nhập ${importedXml.length} công việc từ MS Project XML & đồng bộ DMHS!` : `Đã nhập ${importedXml.length} công việc từ MS Project XML!`, 'success');
          return;
        }
        if (lowerName.endsWith('.mpp')) {
          showMppBinaryGuideModal(file.name);
          return;
        }
      }

      if (!window.XLSX) {
        mgr.showToast('Thư viện đọc Excel chưa sẵn sàng.', 'warning');
        return;
      }
      const wb = window.XLSX.read(buf, { type: 'array' });
      const ws = wb.Sheets[wb.SheetNames[0]];
      const raw = window.XLSX.utils.sheet_to_json(ws, { header: 1, defval: '' });
      const toIso = (v) => {
        if (v === null || v === undefined || v === '') return '';
        if (typeof v === 'number') {
          const dt = new Date(Math.round((v - 25569) * 86400 * 1000));
          return dt.toISOString().slice(0, 10);
        }
        const s = String(v).trim();
        if (/^\d{4}-\d{2}-\d{2}$/.test(s)) return s;
        const m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
        return m ? `${m[3]}-${m[2].padStart(2, '0')}-${m[1].padStart(2, '0')}` : '';
      };

      const imported = [];
      // Kiểm tra xem có phải file MS Project Excel / Excel xuất từ MAIO (header có Task Name / Name + Duration / Start)
      const hdrIdx = raw.findIndex((r) => {
        const joined = r.slice(0, 12).map((c) => String(c || '').toLowerCase()).join('|');
        return (joined.includes('task name') || joined.includes('name')) && (joined.includes('duration') || joined.includes('start'));
      });

      if (hdrIdx >= 0) {
        const hdr = raw[hdrIdx].map((c) => String(c || '').trim().toLowerCase());
        const colIdx = (kws, fallback) => {
          const found = hdr.findIndex((h) => kws.some((k) => h.includes(k)));
          return found >= 0 ? found : fallback;
        };
        const cSec = colIdx(['phần', 'phan', 'section'], 1);
        const cGrp = colIdx(['nhóm', 'nhom', 'group'], 2);
        const cVt = colIdx(['vt', 'vị trí', 'location'], 3);
        const cName = colIdx(['task name', 'công việc', 'name'], 4);
        const cDur = colIdx(['duration', 'ngày', 'days'], 5);
        const cStart = colIdx(['start', 'bắt đầu'], 6);
        const cEnd = colIdx(['finish', 'end', 'kết thúc'], 7);
        const cDep = colIdx(['predecessor', 'phụ thuộc', 'dep'], 8);

        for (let i = hdrIdx + 1; i < raw.length; i++) {
          const r = raw[i];
          const taskName = fixVietnameseFont(String(r[cName] || '').trim());
          if (!taskName) continue;
          const secRaw = String(r[cSec] || '').trim().toUpperCase();
          const section = secRaw === 'A' ? 'A' : 'B';
          const groupTitle = fixVietnameseFont(String(r[cGrp] || '').trim()) || (section === 'A' ? 'VẬT LIỆU ĐẦU VÀO' : 'NGHIỆM THU CÔNG VIỆC');
          const locationCode = cVt >= 0 ? String(r[cVt] || '').trim() : '';
          const start = toIso(r[cStart]) || new Date().toISOString().slice(0, 10);
          const end = toIso(r[cEnd]) || start;
          const durRaw = String(r[cDur] || '').trim();
          const parsedDur = durRaw !== '' ? parseInt(durRaw.replace(/[^\d]/g, ''), 10) : NaN;
          const days = !Number.isNaN(parsedDur) ? Math.max(0, parsedDur) : Math.max(1, diffDays(start, end) + 1);
          imported.push({
            id: `SCH-${Date.now()}-${i}`,
            section,
            groupCode: 'I',
            groupTitle,
            locationCode,
            docNo: '',
            name: taskName,
            testContent: '',
            startDate: start,
            days,
            endDate: days === 0 ? start : (toIso(r[cEnd]) || addDays(start, Math.max(0, days - 1))),
            dep: String(r[cDep] || '').trim(),
          });
        }
      } else {
        // Fallback: định dạng DMHS Excel cũ
        let curSection = 'B';
        let curGroupTitle = 'NGHIỆM THU CÔNG VIỆC';
        raw.forEach((r, i) => {
          const c0 = String(r[0] || '').trim();
          const c3 = String(r[3] || '').trim();
          const c5 = fixVietnameseFont(String(r[5] || '').trim());
          if (c0 === 'A' || c0 === 'B') { curSection = c0; return; }
          if (/^(I|II|III|IV|V|VI)$/i.test(c0) && c5) { curGroupTitle = c5; return; }
          if (c5 && c3) {
            const start = toIso(r[1]) || new Date().toISOString().slice(0, 10);
            const end = toIso(r[2]) || start;
            imported.push({
              id: `SCH-${Date.now()}-${i}`,
              section: curSection,
              groupCode: 'I',
              groupTitle: curGroupTitle,
              locationCode: c3,
              docNo: String(r[4] || '').trim(),
              name: c5,
              testContent: fixVietnameseFont(String(r[6] || '').trim()),
              startDate: start,
              days: Math.max(1, diffDays(start, end) + 1),
              endDate: end,
              dep: '',
            });
          }
        });
      }
      if (!imported.length) {
        mgr.showToast('Không nhận diện được dòng dữ liệu hợp lệ từ file Excel.', 'warning');
        return;
      }
      pushScheduleUndo();
      const curRef = getActiveScheduleRef(mgr);
      curRef.setTasks(imported);
      commitScheduleChange(mgr);
      mgr.saveLocal();
      mgr.render();
      mgr.showToast(curRef.isHscl ? `Đã nhập ${imported.length} dòng tiến độ & tự động tạo DMHS!` : `Đã nhập ${imported.length} dòng tiến độ!`, 'success');
    } catch (err) {
      mgr.showToast(`Lỗi đọc file Excel: ${err.message}`, 'error');
    }
  });
}

async function exportProjectExcel(mgr) {
  const ExcelJS = window.ExcelJS;
  if (!ExcelJS) {
    mgr.showToast('Thư viện ExcelJS chưa sẵn sàng.', 'warning');
    return;
  }
  const tasks = getActiveScheduleRef(mgr).tasks;
  if (!tasks.length) {
    mgr.showToast('Bảng tiến độ đang trống.', 'warning');
    return;
  }
  const { computed } = computeProjectSchedule(tasks);
  const cfg = mgr.getActiveProjectConfig();

  let minDate = computed[0].startDate;
  let maxDate = computed[0].endDate;
  computed.forEach((t) => {
    if (t.startDate < minDate) minDate = t.startDate;
    if (t.endDate > maxDate) maxDate = t.endDate;
  });
  const totalDays = Math.min(90, Math.max(10, diffDays(minDate, maxDate) + 2));

  const wb = new ExcelJS.Workbook();
  const ws = wb.addWorksheet('TienDo_MSProject');

  ws.mergeCells(1, 1, 1, 8 + totalDays);
  const titleCell = ws.getCell(1, 1);
  titleCell.value = `TIẾN ĐỘ THI CÔNG & HỒ SƠ CHẤT LƯỢNG — ${cfg.projectName || 'DỰ ÁN'}`;
  titleCell.font = { bold: true, size: 13 };
  titleCell.alignment = { horizontal: 'left', vertical: 'middle' };

  const headers = ['TT', 'Phần', 'Nhóm', 'VT', 'Task Name (Công việc)', 'Duration', 'Start', 'Finish', 'Predecessors'];
  for (let d = 0; d < totalDays; d++) {
    const dt = addDays(minDate, d).split('-');
    headers.push(`${dt[2]}/${dt[1]}`);
  }
  const hdrRow = ws.addRow(headers);
  hdrRow.eachCell((cell, colNum) => {
    cell.font = { bold: true, size: 9, color: { argb: 'FFFFFFFF' } };
    cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: 'FF1E40AF' } };
    cell.alignment = { horizontal: 'center', vertical: 'middle' };
    cell.border = { top: { style: 'thin' }, left: { style: 'thin' }, bottom: { style: 'thin' }, right: { style: 'thin' } };
    if (colNum >= 10) ws.getColumn(colNum).width = 4.2;
  });
  ws.getColumn(1).width = 5;
  ws.getColumn(2).width = 6;
  ws.getColumn(3).width = 20;
  ws.getColumn(4).width = 6;
  ws.getColumn(5).width = 36;
  ws.getColumn(6).width = 9;
  ws.getColumn(7).width = 11;
  ws.getColumn(8).width = 11;
  ws.getColumn(9).width = 12;

  computed.forEach((t) => {
    const rowVals = [t.stt, t.section, t.groupTitle, t.locationCode, t.name, `${t.days}d`, fmtDate(t.startDate), fmtDate(t.endDate), t.dep || ''];
    for (let d = 0; d < totalDays; d++) rowVals.push('');
    const row = ws.addRow(rowVals);
    const startOff = diffDays(minDate, t.startDate);
    const endOff = diffDays(minDate, t.endDate);
    const barArgb = t.isCritical ? 'FFEF4444' : 'FF3B82F6';
    row.eachCell((cell, colNum) => {
      cell.font = { size: 9 };
      cell.border = { top: { style: 'thin', color: { argb: 'FFE2E8F0' } }, left: { style: 'thin', color: { argb: 'FFE2E8F0' } }, bottom: { style: 'thin', color: { argb: 'FFE2E8F0' } }, right: { style: 'thin', color: { argb: 'FFE2E8F0' } } };
      if (colNum >= 10) {
        const dIdx = colNum - 10;
        if (dIdx >= startOff && dIdx <= endOff) {
          cell.fill = { type: 'pattern', pattern: 'solid', fgColor: { argb: barArgb } };
        }
      }
    });
  });

  const buffer = await wb.xlsx.writeBuffer();
  const blob = new Blob([buffer], { type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet' });
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = `TienDo_Project_${(cfg.projectCode || 'HSCL').replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`;
  a.click();
  setTimeout(() => URL.revokeObjectURL(a.href), 1500);
}

// ==================== TAB 4: DANH MỤC HỒ SƠ (DMHS) ====================
export function renderVbaDmhs(mgr) {
  const cfg = mgr.getActiveProjectConfig();
  const allSchedules = getAllSchedules(mgr);
  const rows = Array.isArray(mgr.data.dmhsRows) ? mgr.data.dmhsRows : [];
  const f = mgr.dmhsFilter || { q: '', section: '', scheduleId: '' };
  const filtered = rows.filter((r) => {
    const rSchId = r.scheduleId || 'hscl';
    if (f.scheduleId && rSchId !== f.scheduleId) return false;
    if (f.section && r.section !== f.section) return false;
    if (f.q && !`${r.name} ${r.locationCode} ${r.docNo} ${r.groupTitle} ${r.scheduleName || ''}`.toLowerCase().includes(f.q.toLowerCase())) return false;
    return true;
  });

  const schNameById = new Map(allSchedules.map((s) => [s.id, s.name]));
  const dmhsBySch = new Map();
  filtered.forEach((r) => {
    const sid = r.scheduleId || 'hscl';
    if (!dmhsBySch.has(sid)) dmhsBySch.set(sid, []);
    dmhsBySch.get(sid).push(r);
  });

  const renderSchGroupRows = (schId, schRows) => {
    const schName = schNameById.get(schId) || schRows[0]?.scheduleName || 'Tiến độ tổng thể';
    const secMap = new Map([['A', new Map()], ['B', new Map()]]);
    const secRomanMap = { A: new Map(), B: new Map() };
    schRows.forEach((r) => {
      const sec = r.section === 'A' ? 'A' : 'B';
      const grpTitle = r.groupTitle || '';
      if (!secRomanMap[sec].has(grpTitle)) {
        secRomanMap[sec].set(grpTitle, toRoman(secRomanMap[sec].size + 1));
      }
      const roman = secRomanMap[sec].get(grpTitle);
      const gKey = `${roman}|||${grpTitle}`;
      if (!secMap.get(sec).has(gKey)) secMap.get(sec).set(gKey, []);
      secMap.get(sec).get(gKey).push(r);
    });

    const schHeaderRow = `
      <tr class="hscl-dmhs-sch-row" style="background:rgba(37,99,235,0.08);">
        <td colspan="12" style="font-weight:800; color:var(--primary); padding:7px 10px;">
          <i class="fa-solid fa-calendar-days" style="margin-right:6px;"></i>Tiến độ: ${esc(schName)} (${schRows.length} mục)
        </td>
      </tr>
    `;

    return schHeaderRow + ['A', 'B'].map((secKey) => {
      const gMap = secMap.get(secKey);
      if (!gMap || gMap.size === 0) return '';
      const hasBothDmhsSec = (secMap.get('A')?.size || 0) > 0 && (secMap.get('B')?.size || 0) > 0;
      const secTitle = secKey === 'A' ? 'VẬT LIỆU ĐẦU VÀO' : 'NGHIỆM THU CÔNG VIỆC';
      return `
        <tr class="hscl-dmhs-sec-row">
          <td style="text-align:center; font-weight:800;">${hasBothDmhsSec ? secKey : ''}</td>
          <td colspan="11" style="font-weight:800;">${secTitle}</td>
        </tr>
        ${Array.from(gMap.entries()).map(([gKey, items]) => {
          const [gCode, gTitle] = gKey.split('|||');
          return `
            <tr class="hscl-dmhs-grp-row">
              <td style="text-align:center; font-weight:700;">${esc(gCode)}</td>
              <td colspan="11" style="font-weight:700;">${esc(gTitle)}</td>
            </tr>
            ${items.map((r) => `
              <tr>
                <td></td>
                <td style="text-align:center;">${fmtDate(r.startDate)}</td>
                <td style="text-align:center;">${fmtDate(r.endDate)}</td>
                <td style="text-align:center; font-weight:700;">${esc(r.locationCode)}</td>
                <td style="text-align:center; font-weight:700;">${esc(r.docNo)}</td>
                <td><strong>${esc(r.name)}</strong></td>
                <td style="font-size:0.76rem;">${esc(r.testContent || '')}</td>
                <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="sampleDate" value="${esc(r.sampleDate || '')}"></td>
                <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="resultDate" value="${esc(r.resultDate || '')}"></td>
                <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="reqDate" value="${esc(r.reqDate || '')}"></td>
                <td><input type="date" class="vba-dmhs-date" data-id="${esc(r.id)}" data-f="accDate" value="${esc(r.accDate || '')}"></td>
                <td style="text-align:center;">
                  <button type="button" class="hscl-btn-accent vba-dmhs-print-btn" data-id="${esc(r.id)}" style="padding:4px 8px; font-size:0.72rem;" title="Mở &amp; In biên bản này">
                    <i class="fa-solid fa-print"></i>
                  </button>
                </td>
              </tr>
            `).join('')}
          `;
        }).join('')}
      `;
    }).join('');
  };

  return `
    <div class="hscl-breadcrumb">Hồ sơ chất lượng &rsaquo; 4. Danh mục Hồ sơ (DMHS)</div>
    <div class="hscl-page-header">
      <div>
        <h1 class="hscl-page-title">Danh mục Hồ sơ (DMHS)</h1>
        <p class="hscl-page-subtitle">Tự động liên kết &amp; thêm/bớt theo từng bảng Tiến độ. Bấm vào nút In ở mỗi dòng để xuất Biên bản / Phiếu YC tương ứng.</p>
      </div>
      <div style="display:flex; gap:8px; flex-wrap:wrap;">
        <button type="button" id="vba-dmhs-resync" class="button button-outline button-sm"><i class="fa-solid fa-arrows-rotate"></i> Đồng bộ lại từ Tiến độ</button>
        <button type="button" id="vba-dmhs-export-xlsx" class="hscl-btn-accent"><i class="fa-solid fa-file-excel"></i> Xuất Excel (DMHS)</button>
      </div>
    </div>

    <div class="hscl-settings-card" style="margin-bottom:12px; padding:14px 18px;">
      <div style="text-align:center; font-size:1.05rem; font-weight:800; text-transform:uppercase; margin-bottom:8px;">DANH MỤC HỒ SƠ</div>
      <div style="display:grid; grid-template-columns: repeat(auto-fit, minmax(280px, 1fr)); gap:4px 18px; font-size:0.81rem;">
        <div><strong>Dự án:</strong> ${esc(cfg.projectName || '—')}</div>
        <div><strong>Công trình / Hạng mục:</strong> ${esc(cfg.projectScope || cfg.projectName || '—')}</div>
        <div><strong>Địa điểm:</strong> ${esc(cfg.location || '—')}</div>
        <div><strong>Tổng thầu EPC:</strong> ${esc(cfg.generalContractor || '—')}</div>
        <div><strong>Tư vấn giám sát:</strong> ${esc(cfg.supervisionConsultant || '—')}</div>
        <div><strong>Đơn vị thi công:</strong> ${esc(cfg.contractors?.[0]?.name || cfg.generalContractor || '—')}</div>
      </div>
    </div>

    <div class="hscl-filter-bar">
      <input type="text" id="vba-dmhs-q" value="${esc(f.q)}" placeholder="Tìm nội dung công việc, tên tiến độ, vị trí, số BB...">
      <select id="vba-dmhs-sch" title="Lọc DMHS theo bảng tiến độ">
        <option value="">Tất cả tiến độ (${allSchedules.length})</option>
        ${allSchedules.map((s) => {
          const cnt = rows.filter((r) => (r.scheduleId || 'hscl') === s.id).length;
          return `<option value="${esc(s.id)}" ${f.scheduleId === s.id ? 'selected' : ''}>${esc(s.name)} (${cnt})</option>`;
        }).join('')}
      </select>
      <select id="vba-dmhs-sec">
        <option value="">Tất cả phần (A &amp; B)</option>
        <option value="A" ${f.section === 'A' ? 'selected' : ''}>A — Hồ sơ Vật liệu đầu vào</option>
        <option value="B" ${f.section === 'B' ? 'selected' : ''}>B — Hồ sơ Nghiệm thu công việc</option>
      </select>
      <span style="margin-left:auto; font-size:0.78rem; color:var(--text-muted); font-weight:600;">${filtered.length} / ${rows.length} biên bản</span>
    </div>

    <div class="hscl-settings-card" style="padding:0; overflow-x:auto;">
      <table class="hscl-table hscl-dmhs-table">
        <thead>
          <tr>
            <th rowspan="2" style="width:42px; text-align:center;">TT</th>
            <th colspan="2" style="text-align:center;">Ngày thi công</th>
            <th rowspan="2" style="width:52px; text-align:center;">Vị trí</th>
            <th rowspan="2" style="width:54px; text-align:center;">Số BB</th>
            <th rowspan="2" style="min-width:220px;">Nội dung công việc</th>
            <th rowspan="2" style="min-width:130px;">Nội dung thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">BB lấy mẫu thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">Kết quả thí nghiệm</th>
            <th rowspan="2" style="width:96px; text-align:center;">Phiếu YC nghiệm thu</th>
            <th rowspan="2" style="width:96px; text-align:center;">Biên bản nghiệm thu</th>
            <th rowspan="2" style="width:74px; text-align:center;">Xuất BB</th>
          </tr>
          <tr>
            <th style="width:88px; text-align:center;">Từ ngày</th>
            <th style="width:88px; text-align:center;">Đến ngày</th>
          </tr>
        </thead>
        <tbody>
          ${filtered.length === 0 ? `
            <tr><td colspan="12" style="text-align:center; padding:28px; color:var(--text-muted);">Chưa có dữ liệu DMHS. Hãy sang tab <strong>3. Tiến độ (Project)</strong> bấm <strong>Nạp mẫu</strong> hoặc nhập tiến độ.</td></tr>
          ` : Array.from(dmhsBySch.entries()).map(([sid, sRows]) => renderSchGroupRows(sid, sRows)).join('')}
        </tbody>
      </table>
    </div>
  `;
}

export function bindVbaDmhs(mgr, root) {
  if (!mgr.dmhsFilter) mgr.dmhsFilter = { q: '', section: '', scheduleId: '' };
  root.querySelector('#vba-dmhs-q')?.addEventListener('input', (e) => {
    mgr.dmhsFilter.q = e.target.value;
    mgr.render();
    const el = document.getElementById('vba-dmhs-q');
    if (el) { el.focus(); el.setSelectionRange(el.value.length, el.value.length); }
  });
  root.querySelector('#vba-dmhs-sch')?.addEventListener('change', (e) => {
    mgr.dmhsFilter.scheduleId = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-dmhs-sec')?.addEventListener('change', (e) => {
    mgr.dmhsFilter.section = e.target.value;
    mgr.render();
  });
  root.querySelector('#vba-dmhs-resync')?.addEventListener('click', () => {
    syncDmhsFromSchedule(mgr);
    mgr.saveLocal();
    mgr.render();
    mgr.showToast('Đã đồng bộ lại DMHS từ Tiến độ!', 'success');
  });
  root.querySelectorAll('.vba-dmhs-date').forEach((inp) => {
    inp.addEventListener('change', () => {
      const row = mgr.data.dmhsRows?.find((x) => x.id === inp.getAttribute('data-id'));
      const f = inp.getAttribute('data-f');
      if (row && f) {
        row[f] = inp.value;
        row.manualDates = true;
        mgr.saveLocal();
      }
    });
  });
  root.querySelectorAll('.vba-dmhs-print-btn').forEach((btn) => {
    btn.addEventListener('click', () => {
      mgr.selectedMinuteRowId = btn.getAttribute('data-id');
      mgr.activeTab = 'minutes';
      mgr.render();
    });
  });
  root.querySelector('#vba-dmhs-export-xlsx')?.addEventListener('click', () => exportDmhsExcel(mgr));
}

function exportDmhsExcel(mgr) {
  if (!window.XLSX) {
    mgr.showToast('Thư viện SheetJS chưa sẵn sàng.', 'warning');
    return;
  }
  const cfg = mgr.getActiveProjectConfig();
  const f = mgr.dmhsFilter || {};
  const allRows = mgr.data.dmhsRows || [];
  const rows = f.scheduleId ? allRows.filter((r) => (r.scheduleId || 'hscl') === f.scheduleId) : allRows;
  const schNameById = new Map(getAllSchedules(mgr).map((s) => [s.id, s.name]));
  const aoa = [
    ['DANH MỤC HỒ SƠ'],
    [`Dự án: ${cfg.projectName || ''}`],
    [`Hạng mục: ${cfg.projectScope || ''}`],
    [`Địa điểm: ${cfg.location || ''}`],
    [`Tổng thầu EPC: ${cfg.generalContractor || ''}`],
    [`Tư vấn giám sát: ${cfg.supervisionConsultant || ''}`],
    ['TT', 'Từ ngày', 'Đến ngày', 'Vị trí', 'Số BB', 'Nội dung công việc', 'Nội dung thí nghiệm', 'BB lấy mẫu TN', 'Kết quả TN', 'Phiếu YC NT', 'Biên bản NT'],
  ];
  let lastSch = '';
  let lastSec = '';
  let lastGrp = '';
  rows.forEach((r) => {
    const sid = r.scheduleId || 'hscl';
    if (sid !== lastSch) {
      lastSch = sid;
      const sName = schNameById.get(sid) || r.scheduleName || 'Tiến độ tổng thể';
      aoa.push(['', '', '', '', '', `TIẾN ĐỘ: ${sName.toUpperCase()}`]);
      lastSec = '';
      lastGrp = '';
    }
    if (r.section !== lastSec) {
      lastSec = r.section;
      aoa.push([r.section, '', '', '', '', r.section === 'A' ? 'HỒ SƠ VẬT LIỆU ĐẦU VÀO' : 'HỒ SƠ NGHIỆM THU CÔNG VIỆC']);
      lastGrp = '';
    }
    const gKey = `${r.groupCode}-${r.groupTitle}`;
    if (gKey !== lastGrp) {
      lastGrp = gKey;
      aoa.push([r.groupCode, '', '', '', '', r.groupTitle]);
    }
    aoa.push(['', fmtDate(r.startDate), fmtDate(r.endDate), r.locationCode, r.docNo, r.name, r.testContent, fmtDate(r.sampleDate), fmtDate(r.resultDate), fmtDate(r.reqDate), fmtDate(r.accDate)]);
  });
  const ws = window.XLSX.utils.aoa_to_sheet(aoa);
  const wb = window.XLSX.utils.book_new();
  window.XLSX.utils.book_append_sheet(wb, ws, 'DMHS');
  window.XLSX.writeFile(wb, `DMHS_${(cfg.projectCode || 'HSCL').replace(/[^a-zA-Z0-9_-]/g, '_')}.xlsx`);
}
