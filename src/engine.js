import JSZip from 'jszip';

export const DEFAULT_CFG = {
  mines: [],
  regions: [],
  mine_aliases: {},
  sub_suffix: '小计',
  total_suffix: '合计',
  gap_rows: 3,
  row_height: 15.6,
  project_aliases: {},
  mine_excel: {},
};

export const HEADERS = [
  '金矿', '工程', '月进尺计划', '周进尺计划', '本周完成', '本周完成率',
  '本周超欠', '累计进度', '累计完成率', '剩余任务', '后期每天', '异常原因',
];

const DATE_RE = /(\d{1,2})\s*月\s*(\d{1,2})\s*日/;
const ISO_DATE_RE = /(20\d{2})[-./](\d{1,2})[-./](\d{1,2})/;
const DOT_DATE_RE = /(?<!\d)(\d{1,2})\s*[月.\-]\s*(\d{1,2})(?!\d)/;
const KEEP_RE = /[0-9a-z\u4e00-\u9fff]+/g;
const IGNORED_REASONS = new Set(['', '无', '正常', '-', '—', '/', '无异常']);

// ============================================================================
// 1. Timezone-safe Date Helpers (UTC day-only arithmetic)
// ============================================================================

export function makeDate(y, m, d) {
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (
    dt.getUTCFullYear() !== y ||
    dt.getUTCMonth() + 1 !== m ||
    dt.getUTCDate() !== d
  ) {
    return null;
  }
  const iso = `${String(y).padStart(4, '0')}-${String(m).padStart(2, '0')}-${String(d).padStart(2, '0')}`;
  return { y, m, d, iso, ms: dt.getTime() };
}

export function parseIsoDate(s) {
  if (!s) return null;
  const m = String(s).trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) return null;
  return makeDate(Number(m[1]), Number(m[2]), Number(m[3]));
}

export function todayDate() {
  const now = new Date();
  return makeDate(now.getFullYear(), now.getMonth() + 1, now.getDate());
}

export function addDays(d, delta) {
  const dt = new Date(d.ms + delta * 86400000);
  return makeDate(dt.getUTCFullYear(), dt.getUTCMonth() + 1, dt.getUTCDate());
}

export function diffDays(a, b) {
  return Math.round((a.ms - b.ms) / 86400000);
}

export function dayOfWeek(d) {
  // 0=Sun, 1=Mon, ..., 4=Thu, 5=Fri, 6=Sat
  return new Date(d.ms).getUTCDay();
}

export function dstr(d) {
  return `${d.m}/${d.d}`;
}

export function dstrZh(d) {
  return `${d.m}月${d.d}日`;
}

export function periodOf(d) {
  if (d.d >= 26) {
    const start = makeDate(d.y, d.m, 26);
    let m = d.m + 1;
    let y = d.y;
    if (m > 12) {
      m = 1;
      y += 1;
    }
    const end = makeDate(y, m, 25);
    return {
      label: `${end.y}-${String(end.m).padStart(2, '0')}`,
      start,
      end,
    };
  }
  let m = d.m - 1;
  let y = d.y;
  if (m < 1) {
    m = 12;
    y -= 1;
  }
  const start = makeDate(y, m, 26);
  const end = makeDate(d.y, d.m, 25);
  return {
    label: `${d.y}-${String(d.m).padStart(2, '0')}`,
    start,
    end,
  };
}

export function daysInPeriod(start, end) {
  return diffDays(end, start) + 1;
}

export function thursdayOnOrBefore(ref) {
  const dow = dayOfWeek(ref); // Thu=4
  const back = (dow - 4 + 7) % 7;
  return addDays(ref, -back);
}

export function thursdayOnOrAfter(ref) {
  const dow = dayOfWeek(ref); // Thu=4
  const fwd = (4 - dow + 7) % 7;
  return addDays(ref, fwd);
}

export function weekWindowFromRef(ref) {
  const thu = thursdayOnOrBefore(ref);
  return { fri: addDays(thu, -6), thu };
}

export function weekWindowContaining(d) {
  // Week is Fri..Thu; if d is Fri..Wed, its week ends on the upcoming Thursday; if Thu, ends on d
  const thu = thursdayOnOrAfter(d);
  return { fri: addDays(thu, -6), thu };
}

export function resolveMonthDay(mm, dd, yearHint, refDate) {
  if (yearHint) {
    return makeDate(yearHint, mm, dd);
  }
  const ref = refDate || todayDate();
  let year = ref.y;
  const cand = makeDate(year, mm, dd);
  if (!cand) return null;
  const delta = diffDays(cand, ref);
  if (delta > 183) year -= 1;
  else if (delta < -183) year += 1;
  return makeDate(year, mm, dd);
}

// ============================================================================
// 2. Config Normalization & String Helpers
// ============================================================================

export function normalizeConfig(rawCfg) {
  const cfg = structuredClone(DEFAULT_CFG);
  if (rawCfg && typeof rawCfg === 'object') {
    if (Array.isArray(rawCfg.mines)) cfg.mines = rawCfg.mines.map(String);
    if (Array.isArray(rawCfg.regions)) {
      cfg.regions = rawCfg.regions
        .filter((r) => r && r.name && Array.isArray(r.mines))
        .map((r) => ({ name: String(r.name), mines: r.mines.map(String) }));
    }
    if (rawCfg.mine_aliases && typeof rawCfg.mine_aliases === 'object') {
      cfg.mine_aliases = { ...rawCfg.mine_aliases };
    }
    if (typeof rawCfg.sub_suffix === 'string' && rawCfg.sub_suffix) cfg.sub_suffix = rawCfg.sub_suffix;
    if (typeof rawCfg.total_suffix === 'string' && rawCfg.total_suffix) cfg.total_suffix = rawCfg.total_suffix;
    if (typeof rawCfg.gap_rows === 'number' && rawCfg.gap_rows >= 0) cfg.gap_rows = rawCfg.gap_rows;
    if (typeof rawCfg.row_height === 'number' && rawCfg.row_height > 0) cfg.row_height = rawCfg.row_height;
    if (rawCfg.project_aliases && typeof rawCfg.project_aliases === 'object') {
      cfg.project_aliases = {};
      for (const [k, v] of Object.entries(rawCfg.project_aliases)) {
        if (v && typeof v === 'object') {
          cfg.project_aliases[canonicalMine(k, cfg)] = { ...v };
        }
      }
    }
    if (rawCfg.mine_excel && typeof rawCfg.mine_excel === 'object') {
      cfg.mine_excel = {};
      for (const [k, v] of Object.entries(rawCfg.mine_excel)) {
        if (v && typeof v === 'object') {
          cfg.mine_excel[canonicalMine(k, cfg)] = structuredClone(v);
        }
      }
    }
  }
  return cfg;
}

export function canonicalMine(mine, cfg) {
  const m = String(mine || '').trim();
  const aliases = cfg?.mine_aliases || {};
  return aliases[m] || m;
}

export function cleanReason(raw) {
  if (raw === null || raw === undefined) return '';
  let s = String(raw).trim();
  s = s.replace(/[。，,;；.]+$/, '').trim();
  if (IGNORED_REASONS.has(s)) return '';
  if (s.length > 2 && s.endsWith('影响')) {
    s = s.slice(0, -2).trim();
  }
  return s;
}

export function num(v) {
  if (v === null || v === undefined || v === '' || typeof v === 'boolean') return 0.0;
  const n = Number(String(v).replace(/[,，]/g, '').trim());
  return Number.isFinite(n) ? n : 0.0;
}

export function numOpt(v) {
  if (v === null || v === undefined || typeof v === 'boolean') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = String(v).replace(/[,，]/g, '').trim();
  if (!s) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

export function roundClean(v) {
  const r = Math.round(Number(v) * 1e6) / 1e6;
  return Math.abs(r - Math.round(r)) < 1e-6 ? Math.round(r) : r;
}

export function normName(s) {
  const t = String(s ?? '').trim().toLowerCase().replace(/（/g, '(').replace(/）/g, ')');
  const matches = t.match(KEEP_RE);
  return matches ? matches.join('') : '';
}

function bigrams(s) {
  const set = new Set();
  if (s.length <= 1) {
    if (s) set.add(s);
    return set;
  }
  for (let i = 0; i < s.length - 1; i++) {
    set.add(s.slice(i, i + 2));
  }
  return set;
}

export function nameSimilarity(a, b) {
  const na = normName(a);
  const nb = normName(b);
  if (!na || !nb) return 0.0;
  if (na === nb) return 1.0;
  const ba = bigrams(na);
  const bb = bigrams(nb);
  let inter = 0;
  for (const x of ba) if (bb.has(x)) inter++;
  const dice = (2 * inter) / (ba.size + bb.size);
  const da = new Set(na.match(/\d+/g) || []);
  const db = new Set(nb.match(/\d+/g) || []);
  const union = new Set([...da, ...db]);
  let dInter = 0;
  for (const x of da) if (db.has(x)) dInter++;
  const jac = union.size > 0 ? dInter / union.size : 0.0;
  return 0.6 * dice + 0.4 * jac;
}

// ============================================================================
// 3. XML Helpers (Works in both Browser DOMParser & Node @xmldom/xmldom)
// ============================================================================

function parseXml(xmlText) {
  const ParserCtor = globalThis.DOMParser;
  if (!ParserCtor) throw new Error('DOMParser is not available');
  const doc = new ParserCtor().parseFromString(xmlText, 'application/xml');
  return doc;
}

function localName(el) {
  if (!el || el.nodeType !== 1) return '';
  if (el.localName) return el.localName;
  const raw = el.tagName || el.nodeName || '';
  const idx = raw.indexOf(':');
  return idx >= 0 ? raw.slice(idx + 1) : raw;
}

function childElements(node, tagName = null) {
  const out = [];
  if (!node || !node.childNodes) return out;
  for (let i = 0; i < node.childNodes.length; i++) {
    const ch = node.childNodes[i];
    if (ch && ch.nodeType === 1) {
      if (!tagName || localName(ch) === tagName) out.push(ch);
    }
  }
  return out;
}

function getAttr(el, name) {
  if (!el || !el.attributes) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    const ln = a.localName || (a.name.includes(':') ? a.name.split(':').pop() : a.name);
    if (ln === name) return a.value;
  }
  return null;
}

function collectWordText(node) {
  // Collect all w:t inside paragraphs, joining paragraphs with '\n'
  const paras = childElements(node, 'p');
  if (!paras.length) {
    let txt = '';
    const stack = [node];
    while (stack.length) {
      const cur = stack.pop();
      if (cur.nodeType === 1 && localName(cur) === 't') {
        txt += cur.textContent || '';
      } else if (cur.childNodes) {
        for (let i = cur.childNodes.length - 1; i >= 0; i--) stack.push(cur.childNodes[i]);
      }
    }
    return txt.trim();
  }
  const lines = [];
  for (const p of paras) {
    let line = '';
    const walk = (n) => {
      if (!n || !n.childNodes) return;
      for (let i = 0; i < n.childNodes.length; i++) {
        const ch = n.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = localName(ch);
        if (ln === 't') line += ch.textContent || '';
        else if (ln === 'br' || ln === 'cr') line += '\n';
        else if (ln === 'tab') line += '\t';
        else walk(ch);
      }
    };
    walk(p);
    lines.push(line);
  }
  return lines.join('\n').trim();
}

// ============================================================================
// 4. DOCX Daily Report Parser (100% client-side via JSZip)
// ============================================================================

export async function parseDocxDaily(arrayBuffer, fileName, { yearHint = null, refDate = null, cfg = DEFAULT_CFG } = {}) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch (e) {
    throw new Error(`无法解压 Word 文件「${fileName}」（请确认是 .docx 格式，而非旧版 .doc）`);
  }
  const docFile = zip.file('word/document.xml');
  if (!docFile) {
    throw new Error(`「${fileName}」不是有效的 .docx 文档（缺少 word/document.xml）`);
  }
  const xmlText = await docFile.async('string');
  const xmlDoc = parseXml(xmlText);
  const body = childElements(xmlDoc.documentElement, 'body')[0];
  if (!body) throw new Error(`「${fileName}」缺少正文内容`);

  const tables = childElements(body, 'tbl');
  if (!tables.length) throw new Error(`「${fileName}」里没有找到表格`);

  // Find the main exploration table (has 金矿 / 工程 / 计划)
  let chosenTbl = null;
  let colIdx = null;
  let headCells = null;

  for (const tbl of tables) {
    const trs = childElements(tbl, 'tr');
    if (trs.length < 2) continue;
    const rawHead = expandRowCells(trs[0]);
    const head = rawHead.map((c) => c.text.replace(/\s+/g, ''));

    const findCol = (keys, exclude = []) => {
      for (let i = 0; i < head.length; i++) {
        const h = head[i];
        if (keys.every((k) => h.includes(k)) && !exclude.some((x) => h.includes(x))) {
          return i;
        }
      }
      return -1;
    };

    const iMine = findCol(['金矿']);
    const iName = findCol(['工程']);
    const iPlan = findCol(['计划']);
    const iToday = findCol(['月', '日'], ['计划']);
    let iCum = findCol(['本月进尺']);
    if (iCum < 0) iCum = findCol(['累计']);
    const iReason = findCol(['情况说明']);

    if (iMine >= 0 && iName >= 0 && iPlan >= 0 && iToday >= 0 && iCum >= 0 && iReason >= 0) {
      chosenTbl = tbl;
      headCells = head;
      colIdx = { iMine, iName, iPlan, iToday, iCum, iReason };
      break;
    }
  }

  if (!chosenTbl) {
    const firstHead = expandRowCells(childElements(tables[0], 'tr')[0]).map((c) => c.text.replace(/\s+/g, ''));
    throw new Error(`「${fileName}」表头缺少必要列（需含 金矿/工程/计划/当日进尺/本月进尺/情况说明），实际表头：${firstHead.join(' | ')}`);
  }

  // Extract date: 1) filename X月X日 or YYYY-MM-DD  2) Table header X月X日  3) document title paragraphs
  let parsedDate = extractDateFromName(fileName, yearHint, refDate);
  if (!parsedDate) {
    const mHdr = headCells[colIdx.iToday].match(DATE_RE);
    if (mHdr) parsedDate = resolveMonthDay(Number(mHdr[1]), Number(mHdr[2]), yearHint, refDate);
  }
  if (!parsedDate) {
    const paras = childElements(body, 'p');
    for (const p of paras.slice(0, 5)) {
      const txt = collectWordText(p);
      const mIso = txt.match(ISO_DATE_RE);
      if (mIso) {
        parsedDate = makeDate(Number(mIso[1]), Number(mIso[2]), Number(mIso[3]));
        break;
      }
      const mZh = txt.match(DATE_RE);
      if (mZh) {
        parsedDate = resolveMonthDay(Number(mZh[1]), Number(mZh[2]), yearHint, refDate);
        break;
      }
    }
  }
  if (!parsedDate) {
    throw new Error(`无法从「${fileName}」文件名或表头识别日期（应含「X月X日」）`);
  }

  const trs = childElements(chosenTbl, 'tr');
  const rows = [];
  let carryMine = '';
  for (let ri = 1; ri < trs.length; ri++) {
    const cells = expandRowCells(trs[ri]);
    const getTxt = (idx) => (idx >= 0 && idx < cells.length ? cells[idx].text.trim() : '');
    const rawMine = getTxt(colIdx.iMine);
    if (rawMine) carryMine = rawMine;
    const mineName = canonicalMine(rawMine || carryMine, cfg);
    const name = getTxt(colIdx.iName).replace(/\s+/g, ' ').trim();
    if (!name) continue;
    rows.push({
      mine: mineName,
      name,
      plan: getTxt(colIdx.iPlan),
      today: getTxt(colIdx.iToday),
      cum: getTxt(colIdx.iCum),
      reason: getTxt(colIdx.iReason),
    });
  }

  return {
    day: parsedDate,
    file: fileName,
    planTitle: headCells[colIdx.iPlan],
    rows,
  };
}

function expandRowCells(tr) {
  const out = [];
  for (const tc of childElements(tr, 'tc')) {
    const tcPr = childElements(tc, 'tcPr')[0];
    let span = 1;
    if (tcPr) {
      const gs = childElements(tcPr, 'gridSpan')[0];
      if (gs) span = Math.max(1, Number(getAttr(gs, 'val')) || 1);
    }
    const text = collectWordText(tc);
    for (let k = 0; k < span; k++) {
      out.push({ text: k === 0 ? text : '' });
    }
  }
  return out;
}

export function extractDateFromName(fileName, yearHint = null, refDate = null) {
  const stem = String(fileName || '').replace(/\.[^.]+$/, '');
  const mIso = stem.match(ISO_DATE_RE);
  if (mIso) {
    return makeDate(Number(mIso[1]), Number(mIso[2]), Number(mIso[3]));
  }
  const mZh = stem.match(DATE_RE);
  if (mZh) {
    return resolveMonthDay(Number(mZh[1]), Number(mZh[2]), yearHint, refDate);
  }
  const mDot = stem.match(DOT_DATE_RE);
  if (mDot) {
    const mm = Number(mDot[1]);
    const dd = Number(mDot[2]);
    if (mm >= 1 && mm <= 12 && dd >= 1 && dd <= 31) {
      return resolveMonthDay(mm, dd, yearHint, refDate);
    }
  }
  return null;
}

// ============================================================================
// 5. Fast Streaming XLSX Supplement Parser (Skips xl/media/* images!)
// ============================================================================

function colLetterToIndex(letters) {
  let n = 0;
  for (const ch of String(letters).toUpperCase()) {
    n = n * 26 + (ch.charCodeAt(0) - 64);
  }
  return n - 1; // 0-based
}

function splitCellRef(ref) {
  const m = String(ref || '').match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return { col: colLetterToIndex(m[1]), row: Number(m[2]) };
}

export async function parseSupplementExcel(arrayBuffer, fileName, { yearHint = null, refDate = null } = {}) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch (e) {
    throw new Error(`无法读取 Excel「${fileName}」（请确认是 .xlsx/.xlsm 格式）`);
  }

  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relsFile) {
    throw new Error(`「${fileName}」不是标准的 .xlsx 工作簿`);
  }

  const wbDoc = parseXml(await wbFile.async('string'));
  const relsDoc = parseXml(await relsFile.async('string'));

  const relMap = new Map();
  for (const rel of childElements(relsDoc.documentElement, 'Relationship')) {
    const id = getAttr(rel, 'Id');
    const target = getAttr(rel, 'Target');
    if (id && target) {
      const clean = target.replace(/^\/+/, '');
      relMap.set(id, clean.startsWith('xl/') ? clean : `xl/${clean}`);
    }
  }

  // Parse sharedStrings.xml once (if present)
  const sharedStrings = [];
  const sstFile = zip.file('xl/sharedStrings.xml');
  if (sstFile) {
    const sstDoc = parseXml(await sstFile.async('string'));
    for (const si of childElements(sstDoc.documentElement, 'si')) {
      let s = '';
      const walkT = (n) => {
        if (!n || !n.childNodes) return;
        for (let i = 0; i < n.childNodes.length; i++) {
          const ch = n.childNodes[i];
          if (ch.nodeType !== 1) continue;
          const ln = localName(ch);
          if (ln === 't') s += ch.textContent || '';
          else if (ln !== 'rPh') walkT(ch);
        }
      };
      walkT(si);
      sharedStrings.push(s);
    }
  }

  // Extract first 30 rows of every worksheet (fast, ignores images)
  const sheetsEl = childElements(wbDoc.documentElement, 'sheets')[0];
  const sheets = {};
  const sheetNames = [];
  for (const sh of childElements(sheetsEl, 'sheet')) {
    const name = getAttr(sh, 'name');
    const rId = getAttr(sh, 'id');
    const target = relMap.get(rId);
    if (!name || !target) continue;
    const zf = zip.file(target);
    if (!zf) continue;
    sheetNames.push(name);
    const shXml = await zf.async('string');
    sheets[name] = parseSheetTopRows(shXml, sharedStrings, 30);
  }

  const detectedDay = extractDateFromName(fileName, yearHint, refDate);
  return {
    file: fileName,
    day: detectedDay,
    sheetNames,
    sheets,
  };
}

function parseSheetTopRows(sheetXml, sharedStrings, maxRow = 30) {
  // Fast regex-slice up to row > maxRow if huge, else full DOM parse
  const doc = parseXml(sheetXml);
  const sheetData = childElements(doc.documentElement, 'sheetData')[0];
  const rowsMap = new Map();
  if (!sheetData) return rowsMap;

  for (const rowEl of childElements(sheetData, 'row')) {
    const rNum = Number(getAttr(rowEl, 'r')) || 0;
    if (rNum > maxRow) break;
    const rowArr = [];
    for (const cEl of childElements(rowEl, 'c')) {
      const ref = splitCellRef(getAttr(cEl, 'r'));
      const col = ref ? ref.col : rowArr.length;
      const t = getAttr(cEl, 't');
      let val = null;
      if (t === 's') {
        const vEl = childElements(cEl, 'v')[0];
        const idx = vEl ? Number(vEl.textContent) : -1;
        val = idx >= 0 && idx < sharedStrings.length ? sharedStrings[idx] : '';
      } else if (t === 'inlineStr') {
        const isEl = childElements(cEl, 'is')[0];
        val = isEl ? isEl.textContent || '' : '';
      } else if (t === 'str') {
        const vEl = childElements(cEl, 'v')[0];
        val = vEl ? vEl.textContent || '' : '';
      } else if (t === 'e') {
        const vEl = childElements(cEl, 'v')[0];
        val = vEl ? vEl.textContent || '#ERR' : '#ERR';
      } else {
        const vEl = childElements(cEl, 'v')[0];
        if (vEl && vEl.textContent !== '') {
          const n = Number(vEl.textContent);
          val = Number.isFinite(n) ? n : vEl.textContent;
        }
      }
      rowArr[col] = val;
    }
    rowsMap.set(rNum, rowArr);
  }
  return rowsMap;
}

function extractMineRowsFromParsedExcel(parsedXl, mcfg) {
  let sheetName = mcfg?.sheet;
  if (!sheetName || !parsedXl.sheets[sheetName]) {
    sheetName = parsedXl.sheetNames.find((s) => s.includes('掘进')) || parsedXl.sheetNames[0];
  }
  const rowsMap = parsedXl.sheets[sheetName];
  if (!rowsMap) return [];

  if (mcfg && mcfg.col) {
    const idx = {};
    for (const [k, v] of Object.entries(mcfg.col)) {
      if (v) idx[k] = colLetterToIndex(v);
    }
    const skip = new Set(mcfg.skip_rows || []);
    const first = mcfg.first || 3;
    const last = mcfg.last || 20;
    const out = [];
    for (let rNo = first; rNo <= last; rNo++) {
      if (skip.has(rNo)) continue;
      const vals = rowsMap.get(rNo);
      if (!vals) continue;
      const nameV = vals[idx.name];
      if (nameV === null || nameV === undefined) continue;
      const nameS = String(nameV).trim();
      if (!nameS || /(小计|合计)$/.test(nameS)) continue;
      const rawToday = vals[idx.today];
      if (typeof rawToday === 'string' && rawToday.startsWith('#')) continue;
      const todayV = numOpt(rawToday);
      if (todayV === null) continue;
      const reasonV = idx.reason !== undefined ? vals[idx.reason] : null;
      out.push({
        row: rNo,
        name: nameS,
        today: todayV,
        reason: todayV === 0 ? cleanReason(reasonV) : '',
      });
    }
    return out;
  }

  // Zero-config smart auto-detection of columns from header rows 1..5
  let headerRow = -1;
  let colName = -1, colToday = -1, colReason = -1;
  for (let rNo = 1; rNo <= 5; rNo++) {
    const vals = rowsMap.get(rNo);
    if (!vals) continue;
    const texts = Array.from(vals, (v) => String(v ?? '').replace(/\s+/g, ''));
    const cName = texts.findIndex((t) => t.includes('工程') || t.includes('掘进地点') || t.includes('项目名称'));
    const cToday = texts.findIndex((t) =>
      (t.includes('当日') || t.includes('本日') || t.includes('今日') || t.includes('今天') || t.includes('日进尺') || t.includes('日完成')) &&
      !t.includes('计划')
    );
    if (cName >= 0 && cToday >= 0) {
      headerRow = rNo;
      colName = cName;
      colToday = cToday;
      colReason = texts.findIndex((t) => t.includes('原因') || t.includes('备注') || t.includes('说明') || t.includes('异常'));
      break;
    }
  }
  if (headerRow < 0) return [];

  const out = [];
  for (let rNo = headerRow + 1; rNo <= headerRow + 18; rNo++) {
    const vals = rowsMap.get(rNo);
    if (!vals) continue;
    const nameV = vals[colName];
    if (nameV === null || nameV === undefined) continue;
    const nameS = String(nameV).trim();
    if (!nameS || /(小计|合计)$/.test(nameS)) continue;
    const rawToday = vals[colToday];
    if (typeof rawToday === 'string' && rawToday.startsWith('#')) continue;
    const todayV = numOpt(rawToday);
    if (todayV === null) continue;
    const reasonV = colReason >= 0 ? vals[colReason] : null;
    out.push({
      row: rNo,
      name: nameS,
      today: todayV,
      reason: todayV === 0 ? cleanReason(reasonV) : '',
    });
  }
  return out;
}

function matchExcelProject(mine, wordName, excelRows, aliases) {
  const alias = aliases?.[mine]?.[wordName];
  if (alias) {
    const hit = excelRows.find((r) => r.name === alias || normName(r.name) === normName(alias));
    if (hit) return hit;
  }
  let best = null;
  let bestSc = 0.0;
  for (const r of excelRows) {
    const sc = nameSimilarity(wordName, r.name);
    if (sc > bestSc) {
      best = r;
      bestSc = sc;
    }
  }
  return bestSc >= 0.45 ? best : null;
}

function buildDaySupplements(md, segProjects, parsedExcels, cfg) {
  const result = { records: new Map(), files: new Map(), missingMines: [] };
  const minesNeeded = [...new Set(segProjects.map(([m]) => m))];
  if (!parsedExcels || !parsedExcels.length) {
    result.missingMines = minesNeeded;
    return result;
  }

  // Filter Excels whose day matches md (or undated fallback if only 1 missing day)
  const dayMatched = parsedExcels.filter((x) => x.day && x.day.iso === md.iso);
  const pool = dayMatched.length ? dayMatched : parsedExcels.filter((x) => !x.day);
  if (!pool.length) {
    result.missingMines = minesNeeded;
    return result;
  }

  const mineExcelCfg = cfg.mine_excel || {};
  const aliases = cfg.project_aliases || {};

  for (const mine of minesNeeded) {
    const mcfg = mineExcelCfg[mine] || null;
    let chosen = null;
    if (mcfg && Array.isArray(mcfg.file_keys) && mcfg.file_keys.length) {
      chosen = pool.find((x) => mcfg.file_keys.some((k) => x.file.includes(k)));
    } else {
      // Zero-config fallback: match mine name prefix (strip 金矿/矿) against Excel filename
      const stem = mine.replace(/(金矿|矿)$/, '');
      if (stem.length >= 2) {
        chosen = pool.find((x) => x.file.includes(stem));
      }
    }
    if (!chosen) {
      result.missingMines.push(mine);
      continue;
    }

    const rows = extractMineRowsFromParsedExcel(chosen, mcfg);
    let matchedAny = false;
    for (const [m, pname] of segProjects) {
      if (m !== mine) continue;
      const er = matchExcelProject(mine, pname, rows, aliases);
      if (er) {
        result.records.set(`${mine}\0${pname}`, {
          today: er.today,
          reason: er.reason,
          file: chosen.file,
          excelName: er.name,
        });
        matchedAny = true;
      }
    }
    if (matchedAny) {
      result.files.set(mine, chosen.file);
    } else {
      result.missingMines.push(mine);
    }
  }
  return result;
}

// ============================================================================
// 6. Weekly Window Detection, Segment Splitting & Core Summarization
// ============================================================================

export function detectCandidateWeeks(dailies) {
  const map = new Map();
  for (const it of dailies) {
    const { fri, thu } = weekWindowContaining(it.day);
    const key = thu.iso;
    if (!map.has(key)) {
      map.set(key, { fri, thu, count: 0, days: [] });
    }
    const entry = map.get(key);
    entry.count += 1;
    entry.days.push(it.day);
  }
  return [...map.values()].sort((a, b) => b.thu.ms - a.thu.ms);
}

export function splitSegments(items, fri = null, thu = null) {
  const segs = [];
  for (const it of items) {
    const { label, start, end } = periodOf(it.day);
    if (segs.length && segs[segs.length - 1].label === label) {
      segs[segs.length - 1].items.push(it);
    } else {
      segs.push({ label, start, end, items: [it] });
    }
  }
  for (const s of segs) {
    s.d0 = s.items[0].day;
    s.d1 = s.items[s.items.length - 1].day;
    s.winStart = fri ? (fri.ms > s.start.ms ? fri : s.start) : s.d0;
    s.winEnd = thu ? (thu.ms < s.end.ms ? thu : s.end) : s.d1;
  }
  return segs;
}

export function segmentTitle(seg) {
  const rng =
    seg.d0.iso === seg.d1.iso
      ? `${seg.d0.m}月${seg.d0.d}日`
      : `${seg.d0.m}月${seg.d0.d}日-${seg.d1.m}月${seg.d1.d}日`;
  return `${rng}各金矿重点掘进周报表（探矿）`;
}

export function summarizeSegment(seg, cfg, { prevCumMap = new Map(), suppByDay = new Map() } = {}) {
  const planTitle = seg.items[0].planTitle;
  const obsByKey = new Map();

  for (const it of seg.items) {
    for (const row of it.rows) {
      const key = `${row.mine}\0${row.name}`;
      if (!obsByKey.has(key)) obsByKey.set(key, { mine: row.mine, name: row.name, obs: [] });
      obsByKey.get(key).obs.push({
        day: it.day,
        plan: num(row.plan),
        today: num(row.today),
        cum: num(row.cum),
        reason: cleanReason(row.reason),
      });
    }
  }

  const periodDays = daysInPeriod(seg.start, seg.end);
  let leftDays = diffDays(seg.end, seg.d1);
  const notes = [];
  const warns = [];
  if (leftDays <= 0) {
    notes.push(`本段结束日 ${seg.d1.iso} 已是结算期最后一天，后期天数记 1 天`);
    leftDays = 1;
  }

  const winStart = seg.winStart || seg.d0;
  const firstOfPeriod = seg.d0.iso === seg.start.iso;
  const projects = [];

  for (const [key, { mine, name, obs }] of obsByKey.entries()) {
    obs.sort((a, b) => a.day.ms - b.day.ms);
    const reasons = new Map();
    let weekToday = 0.0;
    const prevCum = winStart.ms > seg.start.ms && prevCumMap.has(key) ? prevCumMap.get(key) : null;

    const addReason = (rTxt) => {
      if (rTxt) reasons.set(rTxt, (reasons.get(rTxt) || 0) + 1);
    };

    // 1) Leading missing days in this segment
    const firstDay = obs[0].day;
    if (firstDay.ms > winStart.ms) {
      const span = diffDays(firstDay, winStart);
      let suppHead = 0.0;
      const unsuppHead = [];
      for (let k = 0; k < span; k++) {
        const md = addDays(winStart, k);
        const rec = suppByDay.get(md.iso)?.records?.get(key);
        if (rec) {
          suppHead += rec.today;
          addReason(rec.reason);
          notes.push(`${mine} / ${name}：${dstr(md)} 从「${rec.file}」补录 进尺=${rec.today}m${rec.reason ? `，异常=${rec.reason}` : '，正常'}`);
        } else {
          unsuppHead.push(md);
        }
      }
      if (prevCum !== null && !firstOfPeriod) {
        const actualHead = roundClean(obs[0].cum - prevCum - obs[0].today);
        if (unsuppHead.length) {
          const inferred = roundClean(actualHead - suppHead);
          weekToday += actualHead;
          notes.push(`${mine} / ${name}：${unsuppHead.map(dstr).join('、')} 缺报，按前后累计反推进尺 ${inferred}m（缺报日异常原因不计入）`);
        } else if (Math.abs(suppHead - actualHead) > 1e-5) {
          warns.push(`${mine} / ${name}：段首补录进尺(${suppHead})与累计差值(${actualHead})不一致，已按累计差值 ${actualHead} 计入`);
          weekToday += actualHead;
        } else {
          weekToday += suppHead;
        }
      } else {
        weekToday += suppHead;
      }
    }

    // 2) Walk observations & mid-segment missing days
    for (let i = 0; i < obs.length; i++) {
      const cur = obs[i];
      if (i > 0) {
        const prev = obs[i - 1];
        const span = diffDays(cur.day, prev.day);
        if (span > 1) {
          const actualGap = roundClean(cur.cum - prev.cum - cur.today);
          let suppGap = 0.0;
          const unsuppDays = [];
          for (let k = 1; k < span; k++) {
            const md = addDays(prev.day, k);
            const rec = suppByDay.get(md.iso)?.records?.get(key);
            if (rec) {
              suppGap += rec.today;
              addReason(rec.reason);
              notes.push(`${mine} / ${name}：${dstr(md)} 从「${rec.file}」补录 进尺=${rec.today}m${rec.reason ? `，异常=${rec.reason}` : '，正常'}`);
            } else {
              unsuppDays.push(md);
            }
          }
          if (unsuppDays.length) {
            const inferred = roundClean(actualGap - suppGap);
            weekToday += actualGap;
            notes.push(`${mine} / ${name}：${unsuppDays.map(dstr).join('、')} 缺报，按前后累计反推进尺 ${inferred}m（缺报日异常原因不计入）`);
          } else if (Math.abs(suppGap - actualGap) > 1e-5) {
            warns.push(`${mine} / ${name}：缺日补录进尺(${suppGap})与累计差值(${actualGap})不一致，已按累计差值 ${actualGap} 计入`);
            weekToday += actualGap;
          } else {
            weekToday += suppGap;
          }
        } else if (Math.abs((prev.cum + cur.today) - cur.cum) > 1e-5) {
          warns.push(`${mine} / ${name}：${dstr(cur.day)} 累计(${cur.cum}) ≠ 前日累计(${prev.cum}) + 当日(${cur.today})`);
        }
      }
      weekToday += cur.today;
      addReason(cur.reason);
    }

    const lastCum = roundClean(obs[obs.length - 1].cum);
    const plan = roundClean(obs[obs.length - 1].plan || obs[0].plan);
    const weekVal = firstOfPeriod ? lastCum : roundClean(weekToday);

    // 3) Full-week reconciliation check
    if (prevCum !== null && !firstOfPeriod) {
      const expectedWeek = roundClean(lastCum - prevCum);
      if (Math.abs(weekVal - expectedWeek) > 1e-5) {
        warns.push(`${mine} / ${name}：本周完成(${weekVal}) ≠ 期末累计(${lastCum}) - 上期末累计(${prevCum}) = ${expectedWeek}`);
      }
    }

    const reasonTxt = [...reasons.entries()].map(([k, v]) => `${k}影响${v}天`).join('、');
    projects.push({
      mine,
      name,
      plan,
      today: roundClean(weekToday),
      week: weekVal,
      cum: lastCum,
      reasons,
      reasonTxt,
    });
  }

  return {
    projects,
    periodDays,
    leftDays,
    planTitle,
    firstOfPeriod,
    auditNotes: notes,
    reconcileWarns: warns,
    hasPrevBaseline: prevCumMap.size > 0 && winStart.ms > seg.start.ms,
  };
}

// ============================================================================
// 7. Full Pipeline Runner (Input: parsed dailies + optional excels + target week + cfg)
// ============================================================================

export function computeWeeklyReport({ dailies, excels = [], weekEnd = null, cfg: rawCfg = DEFAULT_CFG }) {
  const cfg = normalizeConfig(rawCfg);
  if (!dailies || !dailies.length) {
    throw new Error('请至少上传 1 份日清日结 Word（.docx）文件');
  }

  // Re-canonicalize mine names in case cfg changed after upload
  const allByDay = new Map();
  for (const d of dailies) {
    allByDay.set(d.day.iso, {
      ...d,
      rows: d.rows.map((r) => ({ ...r, mine: canonicalMine(r.mine, cfg) })),
    });
  }
  const itemsAll = [...allByDay.values()].sort((a, b) => a.day.ms - b.day.ms);

  // Determine target week (Fri..Thu)
  let fri, thu;
  if (weekEnd) {
    const we = typeof weekEnd === 'string' ? parseIsoDate(weekEnd) : weekEnd;
    if (!we) throw new Error(`无效的周结束日期：${weekEnd}`);
    thu = thursdayOnOrBefore(we);
    fri = addDays(thu, -6);
  } else {
    // Auto-select latest week present in uploaded dailies
    const weeks = detectCandidateWeeks(itemsAll);
    fri = weeks[0].fri;
    thu = weeks[0].thu;
  }

  const inside = itemsAll.filter((it) => it.day.ms >= fri.ms && it.day.ms <= thu.ms);
  const outside = itemsAll.filter((it) => it.day.ms < fri.ms || it.day.ms > thu.ms);
  if (!inside.length) {
    throw new Error(`所选周报周（${fri.iso} ~ ${thu.iso}）内没有日报，请切换周次或补充上传该周的 Word 日报`);
  }

  const haveSet = new Set(inside.map((it) => it.day.iso));
  const missingDays = [];
  for (let i = 0; i < 7; i++) {
    const d = addDays(fri, i);
    if (!haveSet.has(d.iso)) missingDays.push(d);
  }

  const segs = splitSegments(inside, fri, thu);
  const segmentResults = [];

  for (const seg of segs) {
    const prevDay = addDays(seg.winStart, -1);
    const prevCumMap = new Map();
    if (prevDay.ms >= seg.start.ms && allByDay.has(prevDay.iso)) {
      for (const row of allByDay.get(prevDay.iso).rows) {
        prevCumMap.set(`${row.mine}\0${row.name}`, num(row.cum));
      }
    }

    const segHave = new Set(seg.items.map((it) => it.day.iso));
    const segSpan = diffDays(seg.d1, seg.winStart) + 1;
    const segMissing = [];
    for (let k = 0; k < segSpan; k++) {
      const md = addDays(seg.winStart, k);
      if (!segHave.has(md.iso)) segMissing.push(md);
    }

    const segProjKeys = new Map();
    for (const it of seg.items) {
      for (const row of it.rows) {
        const key = `${row.mine}\0${row.name}`;
        if (!segProjKeys.has(key)) segProjKeys.set(key, [row.mine, row.name]);
      }
    }
    const segProjects = [...segProjKeys.values()];

    const suppByDay = new Map();
    const suppLogs = [];
    for (const md of segMissing) {
      const info = buildDaySupplements(md, segProjects, excels, cfg);
      suppByDay.set(md.iso, info);
      if (info.files.size > 0) {
        const list = [...info.files.entries()].map(([m, fn]) => `${m}(${fn})`).join('、');
        suppLogs.push(`${dstr(md)} 单矿 Excel 补录：${list}`);
      }
      if (info.missingMines.length > 0) {
        suppLogs.push(`${dstr(md)} 缺报金矿：${info.missingMines.join('、')}（进尺按前后累计反推，当天异常原因不计入）`);
      }
    }

    const summary = summarizeSegment(seg, cfg, { prevCumMap, suppByDay });
    const tableModel = buildTableModel(seg, summary, cfg);
    segmentResults.push({
      seg,
      summary,
      tableModel,
      prevDay,
      suppLogs,
    });
  }

  const d0 = segs[0].d0;
  const d1 = segs[segs.length - 1].d1;
  const fileName = `各金矿掘进周报表(${d0.m}.${d0.d}-${d1.m}.${d1.d})_.xlsx`;

  return {
    fri,
    thu,
    inside,
    outside,
    missingDays,
    cfg,
    segments: segmentResults,
    fileName,
  };
}

// ============================================================================
// 8. Build Normalized Row Model (Shared by both HTML Preview & XLSX Writer)
// ============================================================================

export function buildTableModel(seg, summary, cfg) {
  const pd = summary.periodDays;
  const ld = summary.leftDays;
  const byMine = new Map();
  for (const p of summary.projects) {
    if (!byMine.has(p.mine)) byMine.set(p.mine, []);
    byMine.get(p.mine).push(p);
  }

  const hasRegions = Array.isArray(cfg.regions) && cfg.regions.length > 0;
  const regionsToRender = [];
  const unmatchedMines = [];

  if (hasRegions) {
    const configuredMines = new Set();
    for (const reg of cfg.regions) {
      for (const m of reg.mines) configuredMines.add(m);
      regionsToRender.push({ name: reg.name, mines: reg.mines, showRegionTotal: true });
    }
    for (const m of byMine.keys()) {
      if (!configuredMines.has(m)) unmatchedMines.push(m);
    }
    if (unmatchedMines.length) {
      regionsToRender.push({ name: '其他矿区', mines: unmatchedMines, showRegionTotal: true });
    }
  } else {
    // Zero-config mode: group each detected mine cleanly, then directly roll up into 公司合计
    regionsToRender.push({
      name: '',
      mines: [...byMine.keys()],
      showRegionTotal: false,
    });
  }

  const calcMetrics = (plan, week, cum) => {
    const d = pd ? (plan / pd) * 7 : 0;
    const f = d ? week / d : null;
    const g = week - d;
    const i = plan ? cum / plan : null;
    const j = plan - cum;
    const k = ld ? j / ld : null;
    return { plan, d, week, f, g, cum, i, j, k };
  };

  const rows = [];
  const companySourceIndices = [];

  for (const reg of regionsToRender) {
    const minesHere = reg.mines.filter((m) => byMine.has(m) && byMine.get(m).length > 0);
    if (!minesHere.length) continue;

    const mineSubIndices = [];
    for (const mine of minesHere) {
      const items = byMine.get(mine);
      const firstIdx = rows.length;
      let sumPlan = 0, sumWeek = 0, sumCum = 0;

      items.forEach((p, idx) => {
        sumPlan += p.plan;
        sumWeek += p.week;
        sumCum += p.cum;
        const m = calcMetrics(p.plan, p.week, p.cum);
        rows.push({
          type: 'data',
          mine,
          groupSize: items.length,
          groupPos: idx,
          name: p.name,
          reasonTxt: p.reasonTxt,
          ...m,
        });
      });

      const subIdx = rows.length;
      const subM = calcMetrics(roundClean(sumPlan), roundClean(sumWeek), roundClean(sumCum));
      rows.push({
        type: 'mine_sub',
        label: `${mine}${cfg.sub_suffix}`,
        rangeStart: firstIdx,
        rangeEnd: subIdx - 1,
        ...subM,
      });
      mineSubIndices.push(subIdx);
    }

    if (reg.showRegionTotal) {
      const regPlan = mineSubIndices.reduce((s, idx) => s + rows[idx].plan, 0);
      const regWeek = mineSubIndices.reduce((s, idx) => s + rows[idx].week, 0);
      const regCum = mineSubIndices.reduce((s, idx) => s + rows[idx].cum, 0);
      const regIdx = rows.length;
      rows.push({
        type: 'region_total',
        label: `${reg.name}${cfg.total_suffix}`,
        sourceIndices: mineSubIndices,
        ...calcMetrics(roundClean(regPlan), roundClean(regWeek), roundClean(regCum)),
      });
      companySourceIndices.push(regIdx);
    } else {
      companySourceIndices.push(...mineSubIndices);
    }
  }

  if (companySourceIndices.length) {
    const cPlan = companySourceIndices.reduce((s, idx) => s + rows[idx].plan, 0);
    const cWeek = companySourceIndices.reduce((s, idx) => s + rows[idx].week, 0);
    const cCum = companySourceIndices.reduce((s, idx) => s + rows[idx].cum, 0);
    rows.push({
      type: 'company_total',
      label: `公司${cfg.total_suffix}`,
      sourceIndices: companySourceIndices,
      ...calcMetrics(roundClean(cPlan), roundClean(cWeek), roundClean(cCum)),
    });
  }

  return {
    title: segmentTitle(seg),
    periodDays: pd,
    leftDays: ld,
    rows,
    unmatchedMines,
  };
}
