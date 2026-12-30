import {
  DEFAULT_CFG,
  addDays,
  canonicalMine,
  computeDailyReport,
  matchWorkbookToMine,
  mergeConfig,
  normalizeConfig,
  numStr,
  parseBaseDocx,
  parseDrillingPasteText,
  parseExcelWorkbook,
  parseIsoDate,
  todayDate,
} from './engine.js';
import { generateDailyDocx } from './docx-writer.js';

const STORAGE_KEY = 'tunnel_daily_local_cfg_v1';
const BASE_CACHE_KEY = 'tunnel_daily_cached_base_v1';
const PREV_BASE_CACHE_KEY = 'tunnel_daily_prev_base_v1';
const MAX_CACHE_BYTES = 1.5 * 1024 * 1024;
const $ = (id) => document.getElementById(id);

const els = {
  wechatTip: $('wechat-tip'),
  btnCloseWechatTip: $('btn-close-wechat-tip'),

  inputBase: $('input-base'),
  baseDrop: $('base-drop'),
  btnPickBase: $('btn-pick-base'),
  btnRollbackBase: $('btn-rollback-base'),
  btnClearBase: $('btn-clear-base'),
  cacheBanner: $('cache-banner'),
  cacheBannerText: $('cache-banner-text'),
  btnPurgeCache: $('btn-purge-cache'),
  baseInfo: $('base-info'),
  baseFilename: $('base-filename'),
  baseDateTag: $('base-date-tag'),
  targetDate: $('target-date'),
  chkReset: $('chk-reset'),
  baseProjectsSummary: $('base-projects-summary'),

  inputExcels: $('input-excels'),
  excelDrop: $('excel-drop'),
  btnPickExcels: $('btn-pick-excels'),
  btnClearExcels: $('btn-clear-excels'),
  excelChipsWrap: $('excel-chips-wrap'),
  excelCount: $('excel-count'),
  mineMatchHint: $('mine-match-hint'),
  excelChips: $('excel-chips'),
  chkAllowMissing: $('chk-allow-missing'),
  chkKeepPlan: $('chk-keep-plan'),
  uploadErrors: $('upload-errors'),

  drillCard: $('drill-card'),
  drillStatus: $('drill-status'),
  drillPaste: $('drill-paste'),
  btnParseDrill: $('btn-parse-drill'),
  btnClearDrillPaste: $('btn-clear-drill-paste'),
  drillTableWrap: $('drill-table-wrap'),

  btnGenerate: $('btn-generate'),

  resultCard: $('result-card'),
  resultFilename: $('result-filename'),
  downloadActions: document.querySelector('.download-actions'),
  btnDownload: $('btn-download'),
  btnShare: $('btn-share'),
  auditBox: $('audit-box'),
  summaryPreview: $('summary-preview'),
  resultTableWrap: $('result-table-wrap'),

  cfgStatus: $('cfg-status'),
  inputCfg: $('input-cfg'),
  btnImportCfg: $('btn-import-cfg'),
  btnExportCfg: $('btn-export-cfg'),
  btnResetCfg: $('btn-reset-cfg'),
  cfgPaste: $('cfg-paste'),
  btnSavePasteCfg: $('btn-save-paste-cfg'),
  toast: $('toast'),
};

const state = {
  cfg: loadStoredConfig(),
  baseDoc: null,
  baseSourceNote: '', // non-empty when restored from browser localStorage cache
  workbooks: [],   // { id, file, sheetNames, sheets }
  drillEdits: [],  // editable copy of baseDoc.drillRows
  errors: [],
  lastReport: null,
  lastDocxBytes: null,
};

function bytesToBase64(bytes) {
  const arr = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
  let bin = '';
  const chunk = 0x8000;
  for (let i = 0; i < arr.length; i += chunk) {
    bin += String.fromCharCode(...arr.subarray(i, i + chunk));
  }
  return btoa(bin);
}

function base64ToArrayBuffer(b64) {
  const bin = atob(b64);
  const out = new Uint8Array(bin.length);
  for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
  return out.buffer;
}

function readCachedDoc(key) {
  try {
    const raw = localStorage.getItem(key);
    if (!raw) return null;
    const obj = JSON.parse(raw);
    if (!obj?.fileName || !obj?.base64) return null;
    return obj;
  } catch {
    return null;
  }
}

function writeCachedDoc(key, fileName, bytes, source) {
  try {
    const u8 = bytes instanceof Uint8Array ? bytes : new Uint8Array(bytes);
    if (u8.byteLength > MAX_CACHE_BYTES) return false;
    const payload = {
      fileName,
      base64: bytesToBase64(u8),
      source,
      savedAt: new Date().toISOString(),
    };
    localStorage.setItem(key, JSON.stringify(payload));
    return true;
  } catch {
    return false;
  }
}

function clearAllCachedBases() {
  try {
    localStorage.removeItem(BASE_CACHE_KEY);
    localStorage.removeItem(PREV_BASE_CACHE_KEY);
  } catch {
    // ignore
  }
}

function saveGeneratedAsNextBase(baseDoc, fileName, bytes) {
  // Keep yesterday's base in PREV_BASE_CACHE_KEY so user can 1-tap rollback to re-run today
  if (baseDoc?.file && baseDoc?.rawBuffer && baseDoc.file !== fileName) {
    writeCachedDoc(PREV_BASE_CACHE_KEY, baseDoc.file, baseDoc.rawBuffer, 'previous');
  }
  writeCachedDoc(BASE_CACHE_KEY, fileName, bytes, 'generated');
  updateRollbackButton();
}

function updateRollbackButton() {
  const prev = readCachedDoc(PREV_BASE_CACHE_KEY);
  const show = Boolean(prev && (!state.baseDoc || prev.fileName !== state.baseDoc.file));
  els.btnRollbackBase.classList.toggle('hidden', !show);
  if (show) {
    const shortName = prev.fileName.replace(/公司重点探矿工作日总结\.docx$/, '');
    els.btnRollbackBase.textContent = `↩ 退回上份(${shortName})`;
  }
}

let uidSeq = 1;
let toastTimer = null;

function showToast(msg) {
  els.toast.textContent = msg;
  els.toast.classList.remove('hidden');
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => els.toast.classList.add('hidden'), 2600);
}

function loadStoredConfig() {
  try {
    const raw = localStorage.getItem(STORAGE_KEY);
    if (raw) return normalizeConfig(JSON.parse(raw));
  } catch {
    // ignore
  }
  return normalizeConfig(DEFAULT_CFG);
}

function saveStoredConfig(cfg) {
  state.cfg = normalizeConfig(cfg);
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state.cfg));
  } catch {
    // ignore
  }
  renderConfigUI();
restoreCachedBaseOnStartup();
  renderExcelsUI();
}

function escHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

// ============================================================================
// Step 1: Base Word Handling (Manual Upload + Auto-Restore Local Cache)
// ============================================================================

async function loadBaseFromBuffer(buf, name, { sourceNote = '', persistCache = true } = {}) {
  const parsed = await parseBaseDocx(buf, name, {
    refDate: todayDate(),
    cfg: state.cfg,
  });
  state.baseDoc = parsed;
  state.baseSourceNote = sourceNote;
  state.drillEdits = parsed.drillRows.map((r) => ({ ...r }));
  state.lastReport = null;
  state.lastDocxBytes = null;
  els.resultCard.classList.add('hidden');

  if (persistCache) {
    writeCachedDoc(BASE_CACHE_KEY, name, buf, 'uploaded');
  }

  // Auto-set target date: if template is blank use its date or today; else yesterday + 1
  let defaultTarget = todayDate();
  if (parsed.docDate) {
    defaultTarget = parsed.allBlankTemplate ? parsed.docDate : addDays(parsed.docDate, 1);
  }
  els.targetDate.value = defaultTarget.iso;
  els.chkReset.checked = defaultTarget.d === 26 || parsed.allBlankTemplate;

  renderBaseUI();
  renderExcelsUI();
  renderDrillUI();
  updateRollbackButton();
  return parsed;
}

async function handleBaseFile(file) {
  if (!file) return;
  const name = file.name || '';
  if (!name.toLowerCase().endsWith('.docx')) {
    showToast('请上传 .docx 格式的日清日结 Word 文档');
    return;
  }
  try {
    const buf = await file.arrayBuffer();
    const parsed = await loadBaseFromBuffer(buf, name, { sourceNote: '', persistCache: true });
    showToast(`已读取底稿：${parsed.wordRows.length} 项重点探矿工程`);
  } catch (e) {
    showToast(e.message || '读取底稿 Word 失败');
  }
}

async function restoreCachedBaseOnStartup() {
  const cached = readCachedDoc(BASE_CACHE_KEY);
  if (!cached) {
    updateRollbackButton();
    return;
  }
  try {
    const buf = base64ToArrayBuffer(cached.base64);
    const note =
      cached.source === 'generated'
        ? `✓ 已自动载入上次生成的最新底稿（第二天免重传），可直接传今日 Excel`
        : `✓ 已自动恢复本机缓存的底稿，可直接传今日 Excel`;
    await loadBaseFromBuffer(buf, cached.fileName, { sourceNote: note, persistCache: false });
  } catch {
    clearAllCachedBases();
    updateRollbackButton();
  }
}

function renderBaseUI() {
  const bd = state.baseDoc;
  els.baseDrop.classList.toggle('hidden', Boolean(bd));
  els.baseInfo.classList.toggle('hidden', !bd);
  els.btnClearBase.classList.toggle('hidden', !bd);
  if (!bd) {
    els.cacheBanner.classList.add('hidden');
    return;
  }

  const hasCached = Boolean(readCachedDoc(BASE_CACHE_KEY));
  els.cacheBanner.classList.toggle('hidden', !state.baseSourceNote && !hasCached);
  els.cacheBannerText.textContent =
    state.baseSourceNote || '✓ 已保存在手机本地，下次打开将自动带出，无需重复上传底稿';

  els.baseFilename.textContent = bd.file;
  els.baseDateTag.textContent = bd.allBlankTemplate
    ? '新期模板'
    : (bd.docDate ? `底稿 ${bd.docDate.m}月${bd.docDate.d}日` : `${bd.wordRows.length} 项工程`);

  const reset = els.chkReset.checked;
  const rowsHtml = bd.wordRows
    .map(
      (r) => `
      <tr>
        <td>${escHtml(r.mine)}</td>
        <td>${escHtml(r.vein)}</td>
        <td>${escHtml(r.name)}</td>
        <td>${r.plan !== null ? numStr(r.plan) : ''}</td>
        <td>${reset ? '0（归零）' : numStr(r.prevCum)}</td>
        <td>${reset ? '0天（归零）' : `${r.prevAffectedDays}天`}</td>
      </tr>`
    )
    .join('');

  els.baseProjectsSummary.innerHTML = `
    <table class="mini-table">
      <thead>
        <tr>
          <th>金矿</th><th>脉号</th><th>工程</th><th>月计划</th><th>昨日累计基准</th><th>昨日影响天数</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    </table>
  `;
}

// ============================================================================
// Step 2: Mine Excel Handling
// ============================================================================

async function handleExcelFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;
  state.errors = [];
  let added = 0;

  for (const file of files) {
    const name = file.name || '';
    const lower = name.toLowerCase();
    if (name.startsWith('~$')) continue;

    if (lower.endsWith('.json')) {
      try {
        const parsed = JSON.parse(await file.text());
        saveStoredConfig(mergeConfig(state.cfg, parsed));
        showToast(`已导入配置「${name}」`);
      } catch (e) {
        state.errors.push(`配置「${name}」解析失败：${e.message}`);
      }
      continue;
    }

    if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
      try {
        const buf = await file.arrayBuffer();
        const wb = await parseExcelWorkbook(buf, name);
        const idx = state.workbooks.findIndex((x) => x.file === name);
        const item = { id: uidSeq++, ...wb };
        if (idx >= 0) state.workbooks[idx] = item;
        else state.workbooks.push(item);
        added++;
      } catch (e) {
        state.errors.push(e.message || `读取「${name}」失败`);
      }
      continue;
    }

    state.errors.push(`「${name}」不是 .xlsx/.xlsm 表格`);
  }

  renderExcelsUI();
  if (added) showToast(`已导入 ${added} 份矿方报表`);
}

function renderExcelsUI() {
  const count = state.workbooks.length;
  els.excelChipsWrap.classList.toggle('hidden', count === 0);
  els.btnClearExcels.classList.toggle('hidden', count === 0);
  els.excelCount.textContent = String(count);

  const minesInWord = state.baseDoc
    ? [...new Set(state.baseDoc.wordRows.map((r) => canonicalMine(r.rawMine, state.cfg)))]
    : [];

  // Map each workbook to which mine it matches
  const matchedByWb = new Map();
  let matchedMinesCount = 0;
  for (const mine of minesInWord) {
    const { wb } = matchWorkbookToMine(mine, state.workbooks, state.cfg);
    if (wb) {
      matchedByWb.set(wb.id, mine);
      matchedMinesCount++;
    }
  }

  if (minesInWord.length) {
    const missing = minesInWord.filter((m) => !matchWorkbookToMine(m, state.workbooks, state.cfg).wb);
    els.mineMatchHint.textContent = missing.length
      ? `已配对 ${matchedMinesCount}/${minesInWord.length} 矿（缺：${missing.join('、')}）`
      : `全部 ${minesInWord.length} 座金矿报表已齐全 ✓`;
  } else {
    els.mineMatchHint.textContent = '上传底稿 Word 后自动配对各金矿';
  }

  els.excelChips.innerHTML = '';
  for (const wb of state.workbooks) {
    const matchedMine = matchedByWb.get(wb.id);
    const chip = document.createElement('div');
    chip.className = 'file-chip' + (minesInWord.length && !matchedMine ? ' unmatched' : '');
    chip.title = wb.file;
    chip.innerHTML = `
      <span class="chip-badge">${escHtml(matchedMine || '未配对')}</span>
      <span class="chip-name"></span>
      <button class="chip-remove" type="button" aria-label="移除">×</button>
    `;
    chip.querySelector('.chip-name').textContent = wb.file;
    chip.querySelector('.chip-remove').onclick = () => {
      state.workbooks = state.workbooks.filter((x) => x.id !== wb.id);
      renderExcelsUI();
    };
    els.excelChips.appendChild(chip);
  }

  els.uploadErrors.classList.toggle('hidden', state.errors.length === 0);
  els.uploadErrors.innerHTML = '';
  for (const err of state.errors) {
    const div = document.createElement('div');
    div.className = 'alert-item';
    div.textContent = err;
    els.uploadErrors.appendChild(div);
  }
}

// ============================================================================
// Optional Step 2.5: Outsourced Drilling Table
// ============================================================================

function renderDrillUI() {
  const rows = state.drillEdits;
  els.drillCard.classList.toggle('hidden', !rows || rows.length === 0);
  if (!rows || !rows.length) return;

  els.drillStatus.textContent = `已识别 ${rows.length} 个钻孔（${rows.map((r) => r.holeId).filter(Boolean).join(' / ')}），可粘贴文字或直接编辑`;

  const bodyHtml = rows
    .map(
      (r, idx) => `
      <tr>
        <td>${escHtml(r.rightName)}</td>
        <td><strong>${escHtml(r.holeId)}</strong></td>
        <td><input class="cell-input" data-idx="${idx}" data-field="designDepth" value="${escHtml(r.designDepth)}" /></td>
        <td><input class="cell-input" data-idx="${idx}" data-field="today" value="${escHtml(r.today)}" /></td>
        <td><input class="cell-input" data-idx="${idx}" data-field="cum" value="${escHtml(r.cum)}" /></td>
        <td><input class="cell-input wide" data-idx="${idx}" data-field="progress" value="${escHtml(r.progress)}" placeholder="可留空" /></td>
      </tr>`
    )
    .join('');

  els.drillTableWrap.innerHTML = `
    <table class="mini-table">
      <thead>
        <tr><th>矿权</th><th>钻孔编号</th><th>设计孔深(m)</th><th>当天进尺</th><th>累计进尺(m)</th><th>进展情况</th></tr>
      </thead>
      <tbody>${bodyHtml}</tbody>
    </table>
  `;

  els.drillTableWrap.querySelectorAll('.cell-input').forEach((inp) => {
    inp.oninput = () => {
      const idx = Number(inp.dataset.idx);
      const field = inp.dataset.field;
      if (state.drillEdits[idx]) state.drillEdits[idx][field] = inp.value.trim();
    };
  });
}

function applyDrillingPaste() {
  const text = els.drillPaste.value;
  const parsed = parseDrillingPasteText(text, state.drillEdits);
  if (!parsed.length) {
    showToast('未从文本中识别到钻孔编号（如 ZK001）及进尺');
    return;
  }
  let updated = 0;
  for (const item of parsed) {
    const row = state.drillEdits.find((r) => r.holeId.toUpperCase() === item.holeId);
    if (!row) continue;
    if (item.designDepth) row.designDepth = item.designDepth;
    if (item.today !== '') row.today = item.today;
    if (item.cum !== '') row.cum = item.cum;
    updated++;
  }
  renderDrillUI();
  showToast(updated ? `已自动填入 ${updated} 个钻孔的今日进尺与累计` : '文本中的钻孔编号未匹配到底稿表格');
}

// ============================================================================
// Step 3: Compute, Preview, Inline Edit & Export Word
// ============================================================================

async function runGenerate() {
  try {
    const d = parseIsoDate(els.targetDate.value);
    const report = computeDailyReport({
      baseDoc: state.baseDoc,
      workbooks: state.workbooks,
      targetDate: d,
      resetPeriod: els.chkReset.checked,
      allowMissing: els.chkAllowMissing.checked,
      keepPlan: els.chkKeepPlan.checked,
      drillEdits: state.drillEdits,
      cfg: state.cfg,
    });
    const bytes = await generateDailyDocx(state.baseDoc, report);
    state.lastReport = report;
    state.lastDocxBytes = bytes;

    // Auto-remember today's generated Word locally for tomorrow (while keeping current state.baseDoc intact for same-session tweaks)
    saveGeneratedAsNextBase(state.baseDoc, report.fileName, bytes);

    renderResult(report);
    els.resultCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
    showToast(`已生成 ${report.fileName}，并已自动缓存供明天免传底稿使用`);
  } catch (e) {
    showToast(e.message || '生成失败');
  }
}

function rebuildRegionSummariesFromResults(report) {
  if (!state.cfg.regions.length) return;
  const stats = new Map(state.cfg.regions.map((r) => [r.name, { ok: 0, bad: 0, reasons: [] }]));
  for (const res of report.results) {
    if (res.blank) continue;
    const reg = state.cfg.regions.find((r) => r.mines.some((m) => canonicalMine(m, state.cfg) === res.mine));
    if (!reg) continue;
    const st = stats.get(reg.name);
    if (res.state === '正常') st.ok += 1;
    else {
      st.bad += 1;
      const rsn = res.reason || '数据待审核';
      if (!st.reasons.includes(rsn)) st.reasons.push(rsn);
    }
  }
  report.summaryUpdates = new Map();
  for (const [reg, st] of stats.entries()) {
    const tail = st.reasons.map((r, i) => `${i + 1}.${r}`).join(' ');
    report.summaryUpdates.set(
      reg,
      `${reg}重点探矿工程${st.ok}项进度正常${st.bad}项进度异常。异常原因：${tail}`
    );
  }
  renderSummaryPreview(report);
}

function renderSummaryPreview(report) {
  els.summaryPreview.innerHTML = '';
  for (const [, line] of report.summaryUpdates.entries()) {
    const div = document.createElement('div');
    div.className = 'summary-item';
    div.textContent = line;
    els.summaryPreview.appendChild(div);
  }
}

function renderResult(report) {
  els.resultCard.classList.remove('hidden');
  els.resultFilename.textContent = report.fileName;

  // Check Web Share API support
  let canShareFile = false;
  try {
    if (navigator.canShare && typeof File !== 'undefined') {
      const probe = new File([new Uint8Array([1])], report.fileName, {
        type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
      });
      canShareFile = navigator.canShare({ files: [probe] });
    }
  } catch {
    canShareFile = false;
  }
  els.btnShare.classList.toggle('hidden', !canShareFile);
  els.downloadActions.classList.toggle('has-share', canShareFile);

  // Audit messages
  els.auditBox.innerHTML = '';
  const pushAudit = (cls, txt) => {
    const div = document.createElement('div');
    div.className = `audit-line ${cls}`;
    div.textContent = txt;
    els.auditBox.appendChild(div);
  };

  const pendCount = report.results.filter((r) => r.pending).length;
  if (pendCount === 0 && report.alerts.length === 0) {
    pushAudit(
      'audit-ok',
      `校验全部通过：${report.results.length} 项重点探矿工程（结算月 ${report.period.label} 第 ${report.period.dayNo} 天），0 待审核、0 告警 ✓`
    );
  } else if (pendCount > 0) {
    pushAudit('audit-err', `有 ${pendCount} 项工程存在校验异常（已标为「数据待审核」），请核对下表红底行后再下载。`);
  }
  for (const res of report.results) {
    if (res.flags?.length) {
      pushAudit(res.pending ? 'audit-err' : 'audit-warn', `${res.mine} / ${res.name}：${res.flags.join('；')}`);
    }
  }
  for (const a of report.alerts) {
    pushAudit(a.startsWith('⛔') ? 'audit-err' : (a.startsWith('ℹ️') ? 'audit-info' : 'audit-warn'), a);
  }

  renderSummaryPreview(report);

  // Editable result table
  const rowsHtml = report.results
    .map((r, idx) => {
      const rowCls = r.pending ? 'row-pending' : (r.state === '异常' ? 'row-abnormal' : '');
      const tag = r.blank
        ? '<span class="status-tag status-bad">缺报留空</span>'
        : r.pending
          ? '<span class="status-tag status-pend">待审核</span>'
          : r.state === '异常'
            ? '<span class="status-tag status-bad">异常</span>'
            : '<span class="status-tag status-ok">正常</span>';
      return `
        <tr class="${rowCls}">
          <td>${escHtml(r.mine)}</td>
          <td>${escHtml(r.vein)}</td>
          <td>${escHtml(r.name)}</td>
          <td><input class="cell-input" data-idx="${idx}" data-field="plan" value="${escHtml(r.plan)}" /></td>
          <td><input class="cell-input" data-idx="${idx}" data-field="today" value="${escHtml(r.today)}" /></td>
          <td><input class="cell-input" data-idx="${idx}" data-field="cum" value="${escHtml(r.cum)}" /></td>
          <td><input class="cell-input" data-idx="${idx}" data-field="state" value="${escHtml(r.state)}" /></td>
          <td><input class="cell-input wide" data-idx="${idx}" data-field="reason" value="${escHtml(r.reason)}" /></td>
          <td><input class="cell-input" data-idx="${idx}" data-field="note" value="${escHtml(r.note)}" /></td>
          <td>${tag}</td>
        </tr>`;
    })
    .join('');

  els.resultTableWrap.innerHTML = `
    <table class="result-table">
      <thead>
        <tr>
          <th>金矿</th><th>脉号</th><th>工程</th>
          <th>${report.period.planMonth}月计划</th>
          <th>${report.date.m}月${report.date.d}日</th>
          <th>本月进尺</th><th>施工状态</th><th>情况说明</th><th>备注</th><th>状态</th>
        </tr>
      </thead>
      <tbody>${rowsHtml}</tbody>
    </table>
  `;

  els.resultTableWrap.querySelectorAll('.cell-input').forEach((inp) => {
    inp.oninput = () => {
      const idx = Number(inp.dataset.idx);
      const field = inp.dataset.field;
      if (state.lastReport?.results[idx]) {
        state.lastReport.results[idx][field] = inp.value.trim();
        state.lastDocxBytes = null; // mark dirty to re-pack on download
        if (field === 'state' || field === 'reason') {
          rebuildRegionSummariesFromResults(state.lastReport);
        }
      }
    };
  });
}

async function getLatestDocxBytes() {
  if (!state.lastReport || !state.baseDoc) return null;
  // Always include latest drillEdits + inline table edits, and sync latest edits into tomorrow's cached base
  state.lastReport.drillRows = state.drillEdits.map((r) => ({ ...r }));
  state.lastDocxBytes = await generateDailyDocx(state.baseDoc, state.lastReport);
  saveGeneratedAsNextBase(state.baseDoc, state.lastReport.fileName, state.lastDocxBytes);
  return state.lastDocxBytes;
}

async function downloadWord() {
  const bytes = await getLatestDocxBytes();
  if (!bytes) return;
  const blob = new Blob([bytes], {
    type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
  });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = state.lastReport.fileName;
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 4000);
  showToast(`已开始下载 ${state.lastReport.fileName}`);
}

async function shareWord() {
  const bytes = await getLatestDocxBytes();
  if (!bytes) return;
  try {
    const file = new File([bytes], state.lastReport.fileName, {
      type: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document',
    });
    await navigator.share({ title: state.lastReport.fileName, files: [file] });
  } catch (e) {
    if (e?.name !== 'AbortError') downloadWord();
  }
}

// ============================================================================
// Local Config UI (File Import + Direct Paste JSON)
// ============================================================================

function renderConfigUI() {
  const regCount = state.cfg.regions.length;
  const xlCount = Object.keys(state.cfg.mine_excel || {}).length;
  const aliasCount = Object.values(state.cfg.project_aliases || {}).reduce(
    (s, mp) => s + Object.keys(mp || {}).length,
    0
  );
  if (regCount || xlCount || aliasCount) {
    els.cfgStatus.textContent = `已启用本机配置：${regCount} 个矿区 / ${xlCount} 份报表规则 / ${aliasCount} 条工程对照`;
  } else {
    els.cfgStatus.textContent = '未导入配置：自动识别工作表列并按工程相似度匹配';
  }
}

// ============================================================================
// Wire Events
// ============================================================================

if (/MicroMessenger/i.test(navigator.userAgent || '')) {
  els.wechatTip.classList.remove('hidden');
}
els.btnCloseWechatTip.onclick = () => els.wechatTip.classList.add('hidden');

els.btnPickBase.onclick = () => {
  els.inputBase.value = '';
  els.inputBase.click();
};
els.inputBase.onchange = (e) => handleBaseFile(e.target.files?.[0]);
els.btnClearBase.onclick = () => {
  state.baseDoc = null;
  state.baseSourceNote = '';
  state.drillEdits = [];
  state.lastReport = null;
  state.lastDocxBytes = null;
  els.resultCard.classList.add('hidden');
  renderBaseUI();
  renderExcelsUI();
  renderDrillUI();
  updateRollbackButton();
};
els.btnPurgeCache.onclick = () => {
  clearAllCachedBases();
  state.baseSourceNote = '';
  renderBaseUI();
  updateRollbackButton();
  showToast('已清除本机缓存的底稿 Word');
};
els.btnRollbackBase.onclick = async () => {
  const prev = readCachedDoc(PREV_BASE_CACHE_KEY);
  if (!prev) return;
  try {
    const buf = base64ToArrayBuffer(prev.base64);
    await loadBaseFromBuffer(buf, prev.fileName, {
      sourceNote: `↩ 已退回上一份底稿（${prev.fileName}），可修正后重新生成当日 Word`,
      persistCache: true,
    });
    showToast(`已退回底稿：${prev.fileName}`);
  } catch {
    showToast('退回底稿失败，请手动重选');
  }
};

els.targetDate.onchange = () => {
  const d = parseIsoDate(els.targetDate.value);
  if (d && d.d === 26) {
    els.chkReset.checked = true;
    renderBaseUI();
  }
};
els.chkReset.onchange = () => renderBaseUI();

els.btnPickExcels.onclick = () => {
  els.inputExcels.value = '';
  els.inputExcels.click();
};
els.inputExcels.onchange = (e) => handleExcelFiles(e.target.files);
els.btnClearExcels.onclick = () => {
  state.workbooks = [];
  state.errors = [];
  renderExcelsUI();
};

// Drag & Drop support
function wireDrop(zone, onFiles) {
  ['dragenter', 'dragover'].forEach((ev) =>
    zone.addEventListener(ev, (e) => {
      e.preventDefault();
      zone.classList.add('drag-over');
    })
  );
  ['dragleave', 'drop'].forEach((ev) =>
    zone.addEventListener(ev, (e) => {
      e.preventDefault();
      zone.classList.remove('drag-over');
    })
  );
  zone.addEventListener('drop', (e) => {
    if (e.dataTransfer?.files?.length) onFiles(e.dataTransfer.files);
  });
}
wireDrop(els.baseDrop, (fl) => handleBaseFile(fl[0]));
wireDrop(els.excelDrop, (fl) => handleExcelFiles(fl));

els.btnParseDrill.onclick = () => applyDrillingPaste();
els.btnClearDrillPaste.onclick = () => {
  els.drillPaste.value = '';
};

els.btnGenerate.onclick = () => runGenerate();
els.btnDownload.onclick = () => downloadWord();
els.btnShare.onclick = () => shareWord();

els.btnImportCfg.onclick = () => {
  els.inputCfg.value = '';
  els.inputCfg.click();
};
els.inputCfg.onchange = async (e) => {
  const f = e.target.files?.[0];
  if (!f) return;
  try {
    const parsed = JSON.parse(await f.text());
    saveStoredConfig(mergeConfig(state.cfg, parsed));
    showToast(`已导入配置「${f.name}」到当前手机本地`);
  } catch (err) {
    showToast(`配置 JSON 解析失败：${err.message}`);
  }
};
els.btnSavePasteCfg.onclick = () => {
  const raw = els.cfgPaste.value.trim();
  if (!raw) {
    showToast('请先粘贴配置 JSON 内容');
    return;
  }
  try {
    const parsed = JSON.parse(raw);
    saveStoredConfig(mergeConfig(state.cfg, parsed));
    els.cfgPaste.value = '';
    showToast('已保存粘贴的配置到当前手机本地 ✓');
  } catch (err) {
    showToast(`JSON 格式有误：${err.message}`);
  }
};
els.btnExportCfg.onclick = () => {
  const blob = new Blob([JSON.stringify(state.cfg, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = '手机端配置.json';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
};
els.btnResetCfg.onclick = () => {
  saveStoredConfig(DEFAULT_CFG);
  showToast('已清空本机配置，恢复自动识别模式');
};

renderConfigUI();
restoreCachedBaseOnStartup();
