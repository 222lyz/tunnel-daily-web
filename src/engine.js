import JSZip from 'jszip';

export const DEFAULT_CFG = {
  regions: [],        // [{ name: 'XX矿区', mines: ['A金矿', 'B金矿'] }]
  mine_aliases: {},   // { '异体名': '标准名' }
  project_aliases: {},// { '金矿名': { 'Word工程名': 'Excel工程名' } }
  mine_excel: {},     // { '金矿名': { file_keys, sheet, first, last, skip_rows, stop_markers, col, cum_check } }
};

export const PENDING_TEXT = '数据待审核';
export const MISSING_MINE_TEXT = '当日缺报';
export const TITLE_KEY = '公司重点探矿工作日总结';
export const DATE_RE = /(\d{1,2})\s*月\s*(\d{1,2})\s*日/;
export const PLAN_MONTH_RE = /(\d{1,2})\s*月\s*计划/;
export const SUMMARY_RE = /^([^\s，。]{2,8}矿区)重点探矿工程(\d+)项进度正常(\d+)项进度异常。异常原因：/;

const ISO_DATE_RE = /(20\d{2})[-./](\d{1,2})[-./](\d{1,2})/;
const KEEP_RE = /[0-9a-z\u4e00-\u9fff]+/g;

// ============================================================================
// 1. Timezone-Safe Date Helpers
// ============================================================================

export function makeDate(y, m, d) {
  const dt = new Date(Date.UTC(y, m - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() + 1 !== m || dt.getUTCDate() !== d) {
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

export function periodOf(d) {
  if (d.d >= 26) {
    const start = makeDate(d.y, d.m, 26);
    const y = d.m === 12 ? d.y + 1 : d.y;
    const m = d.m === 12 ? 1 : d.m + 1;
    const end = makeDate(y, m, 25);
    return {
      start,
      end,
      label: `${y}-${String(m).padStart(2, '0')}`,
      planMonth: m,
      dayNo: diffDays(d, start) + 1,
    };
  }
  const y = d.m === 1 ? d.y - 1 : d.y;
  const m = d.m === 1 ? 12 : d.m - 1;
  const start = makeDate(y, m, 26);
  const end = makeDate(d.y, d.m, 25);
  return {
    start,
    end,
    label: `${d.y}-${String(d.m).padStart(2, '0')}`,
    planMonth: d.m,
    dayNo: diffDays(d, start) + 1,
  };
}

export function resolveMonthDay(mm, dd, refDate = null) {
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
// 2. Config Normalization & Merging (accepts 配置.json AND 工程对照表.json)
// ============================================================================

export function normalizeConfig(raw) {
  const cfg = structuredClone(DEFAULT_CFG);
  if (!raw || typeof raw !== 'object') return cfg;

  if (Array.isArray(raw.regions)) {
    cfg.regions = raw.regions
      .filter((r) => r && r.name && Array.isArray(r.mines))
      .map((r) => ({ name: String(r.name), mines: r.mines.map(String) }));
  } else if (raw.regions && typeof raw.regions === 'object') {
    cfg.regions = Object.entries(raw.regions)
      .filter(([, ms]) => Array.isArray(ms))
      .map(([name, ms]) => ({ name: String(name), mines: ms.map(String) }));
  }

  if (raw.mine_aliases && typeof raw.mine_aliases === 'object') {
    cfg.mine_aliases = { ...raw.mine_aliases };
  }

  const aliasSource = raw.project_aliases || raw.aliases;
  if (aliasSource && typeof aliasSource === 'object') {
    for (const [m, mp] of Object.entries(aliasSource)) {
      if (mp && typeof mp === 'object') {
        cfg.project_aliases[canonicalMine(m, cfg)] = { ...mp };
      }
    }
  }

  if (raw.mine_excel && typeof raw.mine_excel === 'object') {
    for (const [m, mcfg] of Object.entries(raw.mine_excel)) {
      if (mcfg && typeof mcfg === 'object') {
        cfg.mine_excel[canonicalMine(m, cfg)] = structuredClone(mcfg);
      }
    }
  }

  return cfg;
}

export function mergeConfig(baseCfg, incomingRaw) {
  const base = normalizeConfig(baseCfg);
  if (!incomingRaw || typeof incomingRaw !== 'object') return base;

  // If user imports a standalone 工程对照表.json (only has "aliases"), merge aliases without wiping regions/mine_excel
  const isAliasOnly =
    incomingRaw.aliases &&
    !incomingRaw.regions &&
    !incomingRaw.mine_excel &&
    !incomingRaw.project_aliases;

  if (isAliasOnly) {
    for (const [m, mp] of Object.entries(incomingRaw.aliases)) {
      if (!mp || typeof mp !== 'object') continue;
      const cm = canonicalMine(m, base);
      base.project_aliases[cm] = { ...(base.project_aliases[cm] || {}), ...mp };
    }
    return base;
  }

  const inc = normalizeConfig(incomingRaw);
  if (inc.regions.length) base.regions = inc.regions;
  base.mine_aliases = { ...base.mine_aliases, ...inc.mine_aliases };
  for (const [m, mp] of Object.entries(inc.project_aliases)) {
    base.project_aliases[m] = { ...(base.project_aliases[m] || {}), ...mp };
  }
  for (const [m, mcfg] of Object.entries(inc.mine_excel)) {
    base.mine_excel[m] = mcfg;
  }
  return base;
}

export function canonicalMine(mine, cfg) {
  const m = String(mine || '').trim();
  return (cfg?.mine_aliases || {})[m] || m;
}

// ============================================================================
// 3. Number & String Utilities (100% parity with daily.py)
// ============================================================================

export function toNum(v) {
  if (v === null || v === undefined || typeof v === 'boolean') return null;
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const s = String(v).trim().replace(/[,，]/g, '');
  if (!s) return null;
  const n = Number(s);
  return Number.isFinite(n) ? n : null;
}

export function numStr(v) {
  if (v === null || v === undefined || v === '') return '';
  const f = Number(v);
  if (!Number.isFinite(f)) return '';
  if (Math.abs(f - Math.round(f)) < 1e-9) return String(Math.round(f));
  return f.toFixed(2).replace(/0+$/, '').replace(/\.$/, '');
}

export function cleanCellText(v) {
  if (v === null || v === undefined) return '';
  return String(v).replace(/\r\n|\n|\r/g, ' ').replace(/\s+/g, ' ').trim();
}

export function norm(s) {
  const t = String(s ?? '').trim().toLowerCase().replace(/（/g, '(').replace(/）/g, ')');
  const m = t.match(KEEP_RE);
  return m ? m.join('') : '';
}

function bigrams(s) {
  const set = new Set();
  if (s.length <= 1) {
    if (s) set.add(s);
    return set;
  }
  for (let i = 0; i < s.length - 1; i++) set.add(s.slice(i, i + 2));
  return set;
}

export function similarity(a, b) {
  const na = norm(a);
  const nb = norm(b);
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
// 4. XML Helpers (Works in Browser DOMParser & Node @xmldom/xmldom)
// ============================================================================

export function parseXml(xmlText) {
  const Parser = globalThis.DOMParser;
  if (!Parser) throw new Error('DOMParser unavailable');
  return new Parser().parseFromString(xmlText, 'application/xml');
}

export function localName(el) {
  if (!el || el.nodeType !== 1) return '';
  if (el.localName) return el.localName;
  const raw = el.tagName || el.nodeName || '';
  const idx = raw.indexOf(':');
  return idx >= 0 ? raw.slice(idx + 1) : raw;
}

export function childElements(node, tagName = null) {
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

export function getAttr(el, name) {
  if (!el || !el.attributes) return null;
  for (let i = 0; i < el.attributes.length; i++) {
    const a = el.attributes[i];
    const ln = a.localName || (a.name.includes(':') ? a.name.split(':').pop() : a.name);
    if (ln === name) return a.value;
  }
  return null;
}

export function collectNodeText(node, joinParas = '') {
  const paras = childElements(node, 'p');
  const readPara = (p) => {
    let s = '';
    const walk = (n) => {
      if (!n || !n.childNodes) return;
      for (let i = 0; i < n.childNodes.length; i++) {
        const ch = n.childNodes[i];
        if (ch.nodeType !== 1) continue;
        const ln = localName(ch);
        if (ln === 't') s += ch.textContent || '';
        else if (ln === 'br' || ln === 'cr') s += '\n';
        else if (ln === 'tab') s += '\t';
        else walk(ch);
      }
    };
    walk(p);
    return s;
  };
  if (paras.length) return paras.map(readPara).join(joinParas).trim();
  return readPara(node).trim();
}

// ============================================================================
// 5. Parse Base Word (.docx): Main Table (9 cols) + Drilling Table (8 cols) + Date
// ============================================================================

export async function parseBaseDocx(arrayBuffer, fileName, { refDate = null, cfg = DEFAULT_CFG } = {}) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch {
    throw new Error(`无法打开「${fileName}」（请确认是 .docx 格式，而非旧版 .doc）`);
  }
  const docEntry = zip.file('word/document.xml');
  if (!docEntry) throw new Error(`「${fileName}」缺少 word/document.xml`);

  const xmlText = await docEntry.async('string');
  const xmlDoc = parseXml(xmlText);
  const body = childElements(xmlDoc.documentElement, 'body')[0];
  if (!body) throw new Error(`「${fileName}」正文为空`);

  const tables = childElements(body, 'tbl');
  if (!tables.length) throw new Error(`「${fileName}」里找不到表格`);

  // Main table = first table with 9 columns
  let mainIdx = -1;
  let drillIdx = -1;
  tables.forEach((tbl, ti) => {
    const tr0 = childElements(tbl, 'tr')[0];
    if (!tr0) return;
    const colCount = childElements(tr0, 'tc').length;
    if (mainIdx < 0 && colCount === 9) mainIdx = ti;
    else if (drillIdx < 0 && colCount === 8) drillIdx = ti;
  });
  if (mainIdx < 0) {
    throw new Error(`「${fileName}」里找不到 9 列重点探矿主表（金矿|脉号|工程|计划|当日|本月|状态|说明|备注）`);
  }

  // Extract main table rows (with vMerge carry on col 0)
  const mainTrs = childElements(tables[mainIdx], 'tr');
  const mainHeader = childElements(mainTrs[0], 'tc').map((tc) => collectNodeText(tc, ''));
  const wordRows = [];
  let carryMine = '';
  for (let ri = 1; ri < mainTrs.length; ri++) {
    const tcs = childElements(mainTrs[ri], 'tc');
    const cells = tcs.map((tc) => collectNodeText(tc, ''));
    while (cells.length < 9) cells.push('');
    if (cells[0]) carryMine = cells[0];
    else cells[0] = carryMine;
    if (!cells[2]) continue;

    const noteMatch = (cells[8] || '').match(/(\d+)/);
    const affectedDays = noteMatch ? Number(noteMatch[1]) : 0;
    const cumVal = toNum(cells[5]);
    const isBlankBaseline = cells[4] === '' && cells[5] === '' && cells[6] === '' && cells[8] === '';

    wordRows.push({
      idx: wordRows.length + 1,
      tableRow: ri,
      cells,
      mine: canonicalMine(cells[0], cfg),
      rawMine: cells[0],
      vein: cells[1],
      name: cells[2],
      plan: toNum(cells[3]),
      prevCum: cumVal !== null ? cumVal : 0,
      prevAffectedDays: affectedDays,
      prevState: cells[6],
      isBlankBaseline,
    });
  }

  // Extract outsourced drilling table (Table 1, 8 cols) if present
  const drillRows = [];
  let drillHeader = [];
  if (drillIdx >= 0) {
    const dTrs = childElements(tables[drillIdx], 'tr');
    drillHeader = childElements(dTrs[0], 'tc').map((tc) => collectNodeText(tc, ''));
    for (let ri = 1; ri < dTrs.length; ri++) {
      const cells = childElements(dTrs[ri], 'tc').map((tc) => collectNodeText(tc, ''));
      while (cells.length < 8) cells.push('');
      if (!cells[3] && !cells[1]) continue;
      drillRows.push({
        tableRow: ri,
        seq: cells[0],
        rightName: cells[1],
        vein: cells[2],
        holeId: cells[3],
        designDepth: cells[4],
        today: cells[5],
        cum: cells[6],
        progress: cells[7],
      });
    }
  }

  // Extract base document date (title -> header -> filename)
  const paras = childElements(body, 'p').map((p) => collectNodeText(p, ''));
  let docDate = null;
  const detectDateFromText = (txt) => {
    const mIso = txt.match(ISO_DATE_RE);
    if (mIso) return makeDate(Number(mIso[1]), Number(mIso[2]), Number(mIso[3]));
    const mZh = txt.match(DATE_RE);
    if (mZh) return resolveMonthDay(Number(mZh[1]), Number(mZh[2]), refDate);
    return null;
  };
  for (const pt of paras) {
    if (pt.includes(TITLE_KEY)) {
      docDate = detectDateFromText(pt);
      if (docDate) break;
    }
  }
  if (!docDate) {
    for (const h of mainHeader) {
      if (DATE_RE.test(h)) {
        docDate = detectDateFromText(h);
        if (docDate) break;
      }
    }
  }
  if (!docDate) docDate = detectDateFromText(fileName);

  // Detect summary regions present in base Word paragraphs
  const docRegions = [];
  for (const pt of paras) {
    const m = pt.match(SUMMARY_RE);
    if (m && !docRegions.includes(m[1])) docRegions.push(m[1]);
  }

  const allBlankTemplate = wordRows.length > 0 && wordRows.every((r) => r.isBlankBaseline);

  return {
    file: fileName,
    rawBuffer: arrayBuffer,
    docDate,
    mainTableIndex: mainIdx,
    drillTableIndex: drillIdx,
    mainHeader,
    drillHeader,
    wordRows,
    drillRows,
    docRegions,
    allBlankTemplate,
  };
}

// ============================================================================
// 6. Fast Streaming Mine Excel Reader (Skips xl/media/* images!)
// ============================================================================

function colLetterToIndex(letters) {
  let n = 0;
  for (const ch of String(letters).toUpperCase()) n = n * 26 + (ch.charCodeAt(0) - 64);
  return n - 1;
}

function splitCellRef(ref) {
  const m = String(ref || '').match(/^([A-Z]+)(\d+)$/i);
  if (!m) return null;
  return { col: colLetterToIndex(m[1]), row: Number(m[2]) };
}

export async function parseExcelWorkbook(arrayBuffer, fileName) {
  let zip;
  try {
    zip = await JSZip.loadAsync(arrayBuffer);
  } catch {
    throw new Error(`无法读取「${fileName}」（请确认是有效的 .xlsx/.xlsm 文件）`);
  }
  const wbFile = zip.file('xl/workbook.xml');
  const relsFile = zip.file('xl/_rels/workbook.xml.rels');
  if (!wbFile || !relsFile) throw new Error(`「${fileName}」不是标准 .xlsx 文件`);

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

  const sharedStrings = [];
  const sstFile = zip.file('xl/sharedStrings.xml');
  if (sstFile) {
    const sstDoc = parseXml(await sstFile.async('string'));
    for (const si of childElements(sstDoc.documentElement, 'si')) {
      let s = '';
      const walk = (n) => {
        if (!n || !n.childNodes) return;
        for (let i = 0; i < n.childNodes.length; i++) {
          const ch = n.childNodes[i];
          if (ch.nodeType !== 1) continue;
          const ln = localName(ch);
          if (ln === 't') s += ch.textContent || '';
          else if (ln !== 'rPh') walk(ch);
        }
      };
      walk(si);
      sharedStrings.push(s);
    }
  }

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
    sheets[name] = parseSheetTopRows(await zf.async('string'), sharedStrings, 32);
  }

  return { file: fileName, sheetNames, sheets };
}

function parseSheetTopRows(sheetXml, sharedStrings, maxRow = 32) {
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
      } else if (t === 'str' || t === 'e') {
        const vEl = childElements(cEl, 'v')[0];
        val = vEl ? vEl.textContent || '' : '';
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

export function extractMineRowsFromWorkbook(parsedWb, mcfg = null) {
  let sheetName = mcfg?.sheet;
  if (!sheetName || !parsedWb.sheets[sheetName]) {
    sheetName = parsedWb.sheetNames.find((s) => s.includes('掘进')) || parsedWb.sheetNames[0];
  }
  const rowsMap = parsedWb.sheets[sheetName];
  if (!rowsMap) return { sheet: sheetName || '', rows: [] };

  if (mcfg && mcfg.col) {
    const idx = {};
    for (const [k, v] of Object.entries(mcfg.col)) {
      if (v) idx[k] = colLetterToIndex(v);
    }
    const skip = new Set(mcfg.skip_rows || []);
    const stopMarkers = mcfg.stop_markers || ['金矿小计', '总计'];
    const first = mcfg.first || 3;
    const last = mcfg.last || 25;
    const rows = [];

    for (let rNo = first; rNo <= last; rNo++) {
      const vals = rowsMap.get(rNo);
      if (!vals) continue;
      const aTxt = cleanCellText(vals[0]);
      const bTxt = cleanCellText(vals[1]);
      const nameTxt = cleanCellText(vals[idx.name]);

      if (stopMarkers.some((m) => aTxt.includes(m) || bTxt.includes(m) || nameTxt.includes(m))) {
        break;
      }
      if (skip.has(rNo) || !nameTxt) continue;
      if (nameTxt === '合计' || nameTxt === '小计' || /(小计|合计)$/.test(nameTxt)) continue;

      const rawToday = vals[idx.today];
      rows.push({
        row: rNo,
        name: nameTxt,
        plan: idx.plan !== undefined ? toNum(vals[idx.plan]) : null,
        today: toNum(rawToday),
        cum: idx.cum !== undefined ? toNum(vals[idx.cum]) : null,
        prev: idx.prev !== undefined ? toNum(vals[idx.prev]) : null,
        days: idx.days !== undefined ? toNum(vals[idx.days]) : null,
        reason: idx.reason !== undefined ? cleanCellText(vals[idx.reason]) : '',
        rawToday,
        broken: typeof rawToday === 'string' && rawToday.startsWith('#'),
      });
    }
    return { sheet: sheetName, rows };
  }

  // Zero-config smart auto-detection of sheet columns
  let headerRow = -1;
  let colName = -1, colPlan = -1, colToday = -1, colCum = -1, colPrev = -1, colReason = -1;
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
      colPlan = texts.findIndex((t) => t.includes('月计划') || (t.includes('计划') && !t.includes('日')));
      colCum = texts.findIndex((t) => (t.includes('累计') || t.includes('本月')) && !t.includes('前一') && !t.includes('昨日') && !t.includes('率'));
      colPrev = texts.findIndex((t) => t.includes('前一') || t.includes('昨日累计'));
      colReason = texts.findIndex((t) => t.includes('原因') || t.includes('备注') || t.includes('说明') || t.includes('异常'));
      break;
    }
  }
  if (headerRow < 0) return { sheet: sheetName, rows: [] };

  const rows = [];
  for (let rNo = headerRow + 1; rNo <= headerRow + 22; rNo++) {
    const vals = rowsMap.get(rNo);
    if (!vals) continue;
    const aTxt = cleanCellText(vals[0]);
    const bTxt = cleanCellText(vals[1]);
    const nameTxt = cleanCellText(vals[colName]);
    if (['小计', '总计'].some((m) => aTxt.includes(m) || bTxt.includes(m))) break;
    if (!nameTxt || nameTxt === '合计' || nameTxt === '小计' || /(小计|合计)$/.test(nameTxt)) continue;

    const rawToday = vals[colToday];
    rows.push({
      row: rNo,
      name: nameTxt,
      plan: colPlan >= 0 ? toNum(vals[colPlan]) : null,
      today: toNum(rawToday),
      cum: colCum >= 0 ? toNum(vals[colCum]) : null,
      prev: colPrev >= 0 ? toNum(vals[colPrev]) : null,
      days: null,
      reason: colReason >= 0 ? cleanCellText(vals[colReason]) : '',
      rawToday,
      broken: typeof rawToday === 'string' && rawToday.startsWith('#'),
    });
  }
  return { sheet: sheetName, rows };
}

export function matchWorkbookToMine(mine, workbooks, cfg) {
  const mcfg = cfg.mine_excel?.[mine] || null;
  if (mcfg && Array.isArray(mcfg.file_keys) && mcfg.file_keys.length) {
    const hit = workbooks.find((wb) => mcfg.file_keys.some((k) => wb.file.includes(k)));
    if (hit) return { wb: hit, mcfg };
  }
  const stem = mine.replace(/(金矿|矿)$/, '');
  if (stem.length >= 2) {
    const hit = workbooks.find((wb) => wb.file.includes(stem));
    if (hit) return { wb: hit, mcfg };
  }
  return { wb: null, mcfg };
}

export function matchProjectRow(mine, wordName, excelRows, aliases, minScore = 0.45) {
  const alias = aliases?.[mine]?.[wordName];
  if (alias) {
    const hit = excelRows.find((r) => r.name === alias || norm(r.name) === norm(alias));
    if (hit) return { row: hit, score: 1.0, how: '对照表指定' };
  }
  let best = null;
  let bestSc = 0.0;
  for (const r of excelRows) {
    const sc = similarity(wordName, r.name);
    if (sc > bestSc) {
      best = r;
      bestSc = sc;
    }
  }
  if (!best || bestSc < minScore) {
    return { row: null, score: bestSc, how: '未匹配' };
  }
  return { row: best, score: bestSc, how: '自动匹配' };
}

// ============================================================================
// 7. Generic Outsourced Drilling WeChat Text Parser (0 hardcoded names!)
// ============================================================================

export function parseDrillingPasteText(rawText, existingDrillRows = []) {
  const text = String(rawText || '').trim();
  if (!text) return [];

  // Split blocks around drillhole IDs like ZK001, ZK002, CK01, etc.
  const holeRe = /\b([A-Za-z]{1,4}\d{2,6})\b/g;
  const matches = [...text.matchAll(holeRe)];
  if (!matches.length) return [];

  const updates = [];
  for (let i = 0; i < matches.length; i++) {
    const holeId = matches[i][1].toUpperCase();
    const startIdx = matches[i].index;
    const endIdx = i + 1 < matches.length ? matches[i + 1].index : text.length;
    const chunk = text.slice(startIdx, endIdx);

    const mDesign = chunk.match(/设计孔深[：:\s]*([\d.]+)/);
    const mToday = chunk.match(/(?:今[天日]|当天|当日)进尺[：:\s]*([\d.]+)/);
    const mCum = chunk.match(/累计(?:孔深|进尺)[：:\s]*([\d.]+)/);
    const mProg = chunk.match(/(?:施工进度|进展情况|目前进度)[：:\s]*([^\r\n。；;]+)/);

    const existing = existingDrillRows.find((r) => r.holeId.toUpperCase() === holeId);
    updates.push({
      holeId,
      matchedExisting: Boolean(existing),
      designDepth: mDesign ? numStr(toNum(mDesign[1])) : (existing?.designDepth || ''),
      today: mToday ? numStr(toNum(mToday[1])) : '',
      cum: mCum ? numStr(toNum(mCum[1])) : '',
      progressNote: mProg ? mProg[1].trim() : '',
    });
  }
  return updates;
}

// ============================================================================
// 8. Core Daily Calculation (100% parity with daily.py compute_rows)
// ============================================================================

export function computeDailyReport({
  baseDoc,
  workbooks = [],
  targetDate,
  resetPeriod = false,
  allowMissing = false,
  keepPlan = false,
  drillEdits = null,
  cfg: rawCfg = DEFAULT_CFG,
}) {
  const cfg = normalizeConfig(rawCfg);
  const d = typeof targetDate === 'string' ? parseIsoDate(targetDate) : targetDate;
  if (!baseDoc) throw new Error('请先上传昨天的日清日结 Word（或新期模板 .docx）');
  if (!d) throw new Error('请选择有效的业务日期');

  const period = periodOf(d);
  const minesInWord = [...new Set(baseDoc.wordRows.map((r) => canonicalMine(r.rawMine, cfg)))];

  // Extract Excel rows per mine
  const mineData = new Map();
  const mineFiles = new Map();
  const mineCfgs = new Map();
  const missingMines = [];

  for (const mine of minesInWord) {
    const { wb, mcfg } = matchWorkbookToMine(mine, workbooks, cfg);
    mineCfgs.set(mine, mcfg);
    if (!wb) {
      missingMines.push(mine);
      if (!allowMissing) {
        throw new Error(`缺少「${mine}」的今日 Excel 报表（如需先出稿，请勾选「允许缺矿留空」）`);
      }
      continue;
    }
    const extracted = extractMineRowsFromWorkbook(wb, mcfg);
    mineData.set(mine, extracted.rows);
    mineFiles.set(mine, { file: wb.file, sheet: extracted.sheet, count: extracted.rows.length });
  }

  // Build region map: prefer cfg.regions; keep docRegions keys so summary lines update cleanly
  const regionStats = new Map();
  for (const reg of cfg.regions) {
    regionStats.set(reg.name, { ok: 0, bad: 0, reasons: [] });
  }
  for (const dr of baseDoc.docRegions || []) {
    if (!regionStats.has(dr)) regionStats.set(dr, { ok: 0, bad: 0, reasons: [] });
  }

  const findRegionForMine = (mine) => {
    for (const reg of cfg.regions) {
      if (reg.mines.some((m) => canonicalMine(m, cfg) === mine)) return reg.name;
    }
    return null;
  };

  const results = [];
  const alerts = [];
  const usedRows = new Map();

  for (const wr of baseDoc.wordRows) {
    const mine = canonicalMine(wr.rawMine, cfg);
    const mcfg = mineCfgs.get(mine);
    const prevCum = resetPeriod ? 0 : wr.prevCum;
    const prevDays = resetPeriod ? 0 : wr.prevAffectedDays;

    if (missingMines.includes(mine)) {
      alerts.push(`⚠️ ${mine} 当日报表缺失（已留空）`);
      results.push({
        wr,
        mine,
        vein: wr.vein,
        name: wr.name,
        blank: true,
        pending: false,
        plan: wr.plan !== null ? numStr(wr.plan) : '',
        today: '',
        cum: '',
        state: '',
        reason: '',
        note: '',
        flags: [MISSING_MINE_TEXT],
        how: '缺报',
        score: 0,
      });
      continue;
    }

    const candidates = mineData.get(mine) || [];
    const { row: er, score, how } = matchProjectRow(mine, wr.name, candidates, cfg.project_aliases);
    if (!er) {
      alerts.push(`⛔ 未匹配到 Excel 行：${mine} / ${wr.name}（最高相似度 ${score.toFixed(2)}）`);
      results.push({
        wr,
        mine,
        vein: wr.vein,
        name: wr.name,
        blank: false,
        pending: true,
        plan: wr.plan !== null ? numStr(wr.plan) : '',
        today: '',
        cum: '',
        state: '',
        reason: PENDING_TEXT,
        note: PENDING_TEXT,
        flags: ['未匹配'],
        how,
        score,
      });
      continue;
    }

    if (!usedRows.has(mine)) usedRows.set(mine, new Set());
    usedRows.get(mine).add(er.row);

    const flags = [];
    let today = er.today;
    let todayOk = true;
    if (er.broken || today === null) {
      flags.push('进尺读不到' + (er.broken ? '(#REF!坏公式)' : ''));
      today = 0;
      todayOk = false;
    }
    if (today < 0) flags.push('进尺为负');

    const expPrev = prevCum;
    const expCum = Math.round((expPrev + today) * 1e6) / 1e6;
    const expDays = prevDays + (today === 0 ? 1 : 0);

    // Check 1: cumulative consistency
    if (er.prev !== null && er.prev !== undefined) {
      if (Math.abs(er.prev - expPrev) > 1e-6) {
        flags.push(`前一天累计不符(报${numStr(er.prev)}/应${numStr(expPrev)})`);
      }
    } else if (mcfg?.cum_check === 'ledger' && er.cum !== null && todayOk) {
      if (Math.abs(er.cum - expCum) > 1e-6) {
        flags.push(`累计不符(报${numStr(er.cum)}/应${numStr(expCum)})`);
      }
    }

    // Check 2: soft warning if > 3x daily average plan
    const planVal = er.plan !== null ? er.plan : wr.plan;
    if (planVal && today && today > (planVal / 30) * 3) {
      alerts.push(`⚠️ ${mine} / ${wr.name}：今日进尺 ${numStr(today)} 超过日均计划 3 倍，建议复核`);
    }

    const pending = flags.length > 0;
    let outPlan = keepPlan ? (wr.plan !== null ? numStr(wr.plan) : numStr(planVal)) : numStr(planVal);
    let outToday, outCum, outState, outReason, outNote;

    if (pending) {
      outToday = numStr(er.today !== null ? er.today : today);
      outCum = er.cum !== null ? numStr(er.cum) : '';
      outState = '';
      outReason = PENDING_TEXT;
      outNote = `影响${Math.round(expDays)}天`;
    } else {
      outToday = numStr(today);
      outCum = numStr(expCum);
      outState = today > 0 ? '正常' : '异常';
      outReason = today > 0 ? '' : cleanCellText(er.reason);
      outNote = `影响${Math.round(expDays)}天`;
    }

    const reg = findRegionForMine(mine);
    if (reg && regionStats.has(reg)) {
      const st = regionStats.get(reg);
      if (outState === '正常') st.ok += 1;
      else {
        st.bad += 1;
        const rsn = outReason || PENDING_TEXT;
        if (!st.reasons.includes(rsn)) st.reasons.push(rsn);
      }
    }

    results.push({
      wr,
      mine,
      vein: wr.vein,
      name: wr.name,
      excelRow: er.row,
      excelName: er.name,
      how,
      score,
      blank: false,
      pending,
      flags,
      plan: outPlan,
      today: outToday,
      cum: outCum,
      state: outState,
      reason: outReason,
      note: outNote,
      prevCum,
      prevDays,
      expCum,
      expDays,
    });
  }

  // Only update region summary lines if cfg.regions actually covers mines
  const summaryUpdates = new Map();
  if (cfg.regions.length > 0) {
    for (const [reg, st] of regionStats.entries()) {
      const hasMine = cfg.regions.some((r) => r.name === reg);
      if (!hasMine) continue;
      const tail = st.reasons.map((r, i) => `${i + 1}.${r}`).join(' ');
      summaryUpdates.set(
        reg,
        `${reg}重点探矿工程${st.ok}项进度正常${st.bad}项进度异常。异常原因：${tail}`
      );
    }
  } else if (baseDoc.docRegions.length > 0) {
    alerts.push('ℹ️ 未导入矿区配置，正文矿区汇总句将保持原样（底部导入配置后可自动更新汇总句）');
  }

  // Merge outsourced drilling rows with any user edits
  const finalDrillRows = baseDoc.drillRows.map((dr) => {
    const ed = drillEdits?.find((x) => x.tableRow === dr.tableRow || x.holeId === dr.holeId);
    return ed
      ? {
          ...dr,
          designDepth: ed.designDepth ?? dr.designDepth,
          today: ed.today ?? dr.today,
          cum: ed.cum ?? dr.cum,
          progress: ed.progress ?? dr.progress,
        }
      : { ...dr };
  });

  const fileName = `${d.m}月${d.d}日${TITLE_KEY}.docx`;

  return {
    date: d,
    period,
    resetPeriod,
    keepPlan,
    results,
    alerts,
    mineFiles,
    summaryUpdates,
    drillRows: finalDrillRows,
    fileName,
  };
}
