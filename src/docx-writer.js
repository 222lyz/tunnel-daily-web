import JSZip from 'jszip';
import {
  DATE_RE,
  PLAN_MONTH_RE,
  SUMMARY_RE,
  TITLE_KEY,
  childElements,
  collectNodeText,
  localName,
  parseXml,
} from './engine.js';

const W_NS = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
const XML_NS = 'http://www.w3.org/XML/1998/namespace';

function createWEl(doc, tag) {
  return doc.createElementNS(W_NS, `w:${tag}`);
}

/**
 * Losslessly replace paragraph text while preserving the first run's <w:rPr>
 * (or <w:pPr>/<w:rPr> for empty template cells). Never emits <w:br/>!
 * Exact XML parity with daily.py _set_runs_text().
 */
function setRunsText(doc, pEl, text) {
  const runs = childElements(pEl, 'r');
  let keepRPr = null;
  for (const r of runs) {
    const rPr = childElements(r, 'rPr')[0];
    if (!keepRPr && rPr) keepRPr = rPr.cloneNode(true);
    pEl.removeChild(r);
  }
  if (!keepRPr) {
    const pPr = childElements(pEl, 'pPr')[0];
    if (pPr) {
      const mark = childElements(pPr, 'rPr')[0];
      if (mark) keepRPr = mark.cloneNode(true);
    }
  }
  for (const tag of ['br', 'cr', 'tab']) {
    for (const el of childElements(pEl, tag)) {
      pEl.removeChild(el);
    }
  }

  const str = text === null || text === undefined ? '' : String(text);
  if (str === '') return;

  const newR = createWEl(doc, 'r');
  if (keepRPr) newR.appendChild(keepRPr);
  const tEl = createWEl(doc, 't');
  tEl.setAttributeNS(XML_NS, 'xml:space', 'preserve');
  tEl.textContent = str;
  newR.appendChild(tEl);

  const pPr = childElements(pEl, 'pPr')[0];
  if (pPr && pPr.nextSibling) {
    pEl.insertBefore(newR, pPr.nextSibling);
  } else if (pPr) {
    pEl.appendChild(newR);
  } else if (pEl.firstChild) {
    pEl.insertBefore(newR, pEl.firstChild);
  } else {
    pEl.appendChild(newR);
  }
}

/**
 * Exact parity with daily.py set_cell_text(): splits by '\n', preserves every
 * paragraph's <w:pPr> & run formatting, never inserts <w:br/>.
 */
function setCellText(doc, tcEl, text) {
  const str = text === null || text === undefined ? '' : String(text);
  const lines = str.split('\n');
  while (lines.length && lines[lines.length - 1] === '') lines.pop();

  let ps = childElements(tcEl, 'p');
  if (!ps.length) {
    const p = createWEl(doc, 'p');
    tcEl.appendChild(p);
    ps = [p];
  }
  while (ps.length < lines.length) {
    const lastP = ps[ps.length - 1];
    const cloned = lastP.cloneNode(true);
    for (const ch of Array.from(cloned.childNodes)) {
      if (ch.nodeType !== 1 || localName(ch) !== 'pPr') {
        cloned.removeChild(ch);
      }
    }
    if (lastP.nextSibling) tcEl.insertBefore(cloned, lastP.nextSibling);
    else tcEl.appendChild(cloned);
    ps = childElements(tcEl, 'p');
  }
  for (let i = 0; i < ps.length; i++) {
    setRunsText(doc, ps[i], i < lines.length ? lines[i] : '');
  }
}

export async function generateDailyDocx(baseDoc, report) {
  const zip = await JSZip.loadAsync(baseDoc.rawBuffer);
  const docFile = zip.file('word/document.xml');
  if (!docFile) throw new Error('底稿 Word 缺少 word/document.xml');

  const rawXml = await docFile.async('string');
  const xmlDoc = parseXml(rawXml);
  const body = childElements(xmlDoc.documentElement, 'body')[0];
  const tables = childElements(body, 'tbl');
  const mainTbl = tables[baseDoc.mainTableIndex];
  const mainTrs = childElements(mainTbl, 'tr');

  const newDay = `${report.date.m}月${report.date.d}日`;
  const planMonth = report.period.planMonth;

  // 1. Update document title date & region summary paragraphs
  for (const pEl of childElements(body, 'p')) {
    const txt = collectNodeText(pEl, '');
    if (txt.includes(TITLE_KEY) && DATE_RE.test(txt)) {
      const next = txt.replace(DATE_RE, newDay);
      if (next !== txt) setRunsText(xmlDoc, pEl, next);
      continue;
    }
    const mSum = txt.match(SUMMARY_RE);
    if (mSum && report.summaryUpdates.has(mSum[1])) {
      const next = report.summaryUpdates.get(mSum[1]);
      if (next !== txt) setRunsText(xmlDoc, pEl, next);
    }
  }

  // 2. Update Table 0 header date & settlement plan month (preserving 2-paragraph cell layout!)
  const hdrTcs = childElements(mainTrs[0], 'tc');
  for (const tc of hdrTcs) {
    const joined = collectNodeText(tc, '');
    const withNl = collectNodeText(tc, '\n');
    if (DATE_RE.test(joined)) {
      const next = withNl.replace(DATE_RE, newDay);
      if (next !== withNl) setCellText(xmlDoc, tc, next);
    } else if (PLAN_MONTH_RE.test(joined)) {
      const next = withNl.replace(PLAN_MONTH_RE, `${planMonth}月计划`);
      if (next !== withNl) setCellText(xmlDoc, tc, next);
    }
  }

  // 3. Update Table 0 data rows (cols 4..8, and col 3 plan if changed & not keepPlan)
  for (const res of report.results) {
    const tr = mainTrs[res.wr.tableRow];
    if (!tr) continue;
    const tcs = childElements(tr, 'tc');
    if (tcs.length < 9) continue;

    if (res.plan && !report.keepPlan) {
      const curPlan = collectNodeText(tcs[3], '');
      if (curPlan !== res.plan) setCellText(xmlDoc, tcs[3], res.plan);
    }
    setCellText(xmlDoc, tcs[4], res.today ?? '');
    setCellText(xmlDoc, tcs[5], res.cum ?? '');
    setCellText(xmlDoc, tcs[6], res.state ?? '');
    setCellText(xmlDoc, tcs[7], res.reason ?? '');
    setCellText(xmlDoc, tcs[8], res.note ?? '');
  }

  // 4. Update Table 1 outsourced drilling rows (if present)
  if (baseDoc.drillTableIndex >= 0 && report.drillRows && report.drillRows.length) {
    const drillTbl = tables[baseDoc.drillTableIndex];
    const drillTrs = childElements(drillTbl, 'tr');
    for (const dr of report.drillRows) {
      const tr = drillTrs[dr.tableRow];
      if (!tr) continue;
      const tcs = childElements(tr, 'tc');
      if (tcs.length < 8) continue;
      if (collectNodeText(tcs[4], '') !== dr.designDepth) setCellText(xmlDoc, tcs[4], dr.designDepth);
      if (collectNodeText(tcs[5], '') !== dr.today) setCellText(xmlDoc, tcs[5], dr.today);
      if (collectNodeText(tcs[6], '') !== dr.cum) setCellText(xmlDoc, tcs[6], dr.cum);
      if (collectNodeText(tcs[7], '') !== dr.progress) setCellText(xmlDoc, tcs[7], dr.progress);
    }
  }

  const Serializer = globalThis.XMLSerializer;
  if (!Serializer) throw new Error('XMLSerializer unavailable');
  let outXml = new Serializer().serializeToString(xmlDoc);
  if (!outXml.startsWith('<?xml')) {
    outXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + outXml;
  }

  zip.file('word/document.xml', outXml);
  return zip.generateAsync({
    type: 'uint8array',
    compression: 'DEFLATE',
    compressionOptions: { level: 6 },
  });
}
