import {
  DEFAULT_CFG,
  HEADERS,
  addDays,
  computeWeeklyReport,
  detectCandidateWeeks,
  dstr,
  dstrZh,
  normalizeConfig,
  parseDocxDaily,
  parseIsoDate,
  parseSupplementExcel,
  todayDate,
  thursdayOnOrBefore,
} from './engine.js';
import { generateWeeklyXlsx } from './xlsx-writer.js';

const STORAGE_KEY = 'tunnel_weekly_local_cfg_v1';
const WEEKDAY_LABELS = ['日', '一', '二', '三', '四', '五', '六'];

const $ = (id) => document.getElementById(id);

const els = {
  wechatTip: $('wechat-tip'),
  btnCloseWechatTip: $('btn-close-wechat-tip'),
  dropZone: $('drop-zone'),
  inputDocx: $('input-docx'),
  inputExcel: $('input-excel'),
  inputCfg: $('input-cfg'),
  btnPickDocx: $('btn-pick-docx'),
  btnPickExcel: $('btn-pick-excel'),
  btnClearFiles: $('btn-clear-files'),
  dailyListWrap: $('daily-list-wrap'),
  dailyCount: $('daily-count'),
  dailyChips: $('daily-chips'),
  excelListWrap: $('excel-list-wrap'),
  excelCount: $('excel-count'),
  excelChips: $('excel-chips'),
  uploadErrors: $('upload-errors'),

  weekCard: $('week-card'),
  weekSelect: $('week-select'),
  weekEndInput: $('week-end-input'),
  yearInput: $('year-input'),
  calendarStrip: $('calendar-strip'),
  weekMeta: $('week-meta'),
  btnGenerate: $('btn-generate'),

  resultCard: $('result-card'),
  resultFilename: $('result-filename'),
  downloadActions: document.querySelector('.download-actions'),
  btnDownload: $('btn-download'),
  btnShare: $('btn-share'),
  auditBox: $('audit-box'),
  previewTables: $('preview-tables'),

  cfgDetails: $('cfg-details'),
  cfgStatus: $('cfg-status'),
  btnImportCfg: $('btn-import-cfg'),
  btnExportCfg: $('btn-export-cfg'),
  btnResetCfg: $('btn-reset-cfg'),
  btnAddRegion: $('btn-add-region'),
  regionList: $('region-list'),
  regionEmpty: $('region-empty'),
  toast: $('toast'),
};

const state = {
  cfg: loadStoredConfig(),
  dailies: [],     // { id, day, file, planTitle, rows, rawBuffer }
  excels: [],      // { id, day, file, sheetNames, sheets }
  errors: [],
  selectedWeekEnd: '', // YYYY-MM-DD (Thursday)
  yearHint: null,
  lastReport: null,
  lastXlsxBytes: null,
};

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
    // ignore storage errors
  }
  return normalizeConfig(DEFAULT_CFG);
}

function saveStoredConfig(cfg) {
  state.cfg = normalizeConfig(cfg);
  try {
    localStorage.setItem(STORAGE_KEY, JSON.stringify(state.cfg));
  } catch {
    // ignore storage errors
  }
  renderConfigUI();
}

function isWeChatBrowser() {
  return /MicroMessenger/i.test(navigator.userAgent || '');
}

function fmtNum(v, decimals = 2) {
  if (v === null || v === undefined || !Number.isFinite(Number(v))) return '';
  const n = Number(v);
  if (decimals === 0) return String(Math.round(n * 1e6) / 1e6);
  return n.toFixed(decimals);
}

function fmtPct(v) {
  if (v === null || v === undefined || !Number.isFinite(Number(v))) return '';
  return `${(Number(v) * 100).toFixed(2)}%`;
}

// ============================================================================
// File Upload & Parsing
// ============================================================================

async function handleFiles(fileList) {
  const files = Array.from(fileList || []);
  if (!files.length) return;

  state.errors = [];
  let addedDocx = 0;
  let addedExcel = 0;

  for (const file of files) {
    const name = file.name || '';
    const lower = name.toLowerCase();
    if (name.startsWith('~$')) continue;

    if (lower.endsWith('.json')) {
      try {
        const text = await file.text();
        const parsed = JSON.parse(text);
        saveStoredConfig(parsed);
        showToast(`已导入本地配置「${name}」`);
      } catch (e) {
        state.errors.push(`配置「${name}」解析失败：${e.message}`);
      }
      continue;
    }

    if (lower.endsWith('.docx')) {
      try {
        const buf = await file.arrayBuffer();
        const parsed = await parseDocxDaily(buf, name, {
          yearHint: state.yearHint,
          refDate: todayDate(),
          cfg: state.cfg,
        });
        // Replace existing entry with same date
        const idx = state.dailies.findIndex((d) => d.day.iso === parsed.day.iso);
        const item = { id: uidSeq++, ...parsed, rawBuffer: buf };
        if (idx >= 0) state.dailies[idx] = item;
        else state.dailies.push(item);
        addedDocx++;
      } catch (e) {
        state.errors.push(e.message || `解析「${name}」失败`);
      }
      continue;
    }

    if (lower.endsWith('.xlsx') || lower.endsWith('.xlsm')) {
      try {
        const buf = await file.arrayBuffer();
        const parsed = await parseSupplementExcel(buf, name, {
          yearHint: state.yearHint,
          refDate: todayDate(),
        });
        const idx = state.excels.findIndex((x) => x.file === name);
        const item = { id: uidSeq++, ...parsed };
        if (idx >= 0) state.excels[idx] = item;
        else state.excels.push(item);
        addedExcel++;
      } catch (e) {
        state.errors.push(e.message || `读取 Excel「${name}」失败`);
      }
      continue;
    }

    if (lower.endsWith('.doc') || lower.endsWith('.xls')) {
      state.errors.push(`「${name}」是旧版二进制格式，请先另存为 .docx / .xlsx 后再上传`);
    } else {
      state.errors.push(`暂不支持的文件类型：「${name}」`);
    }
  }

  state.dailies.sort((a, b) => a.day.ms - b.day.ms);

  // Auto-select latest candidate week when uploading first batch or if current selection has no docs
  if (state.dailies.length) {
    const weeks = detectCandidateWeeks(state.dailies);
    const hasCurrent = weeks.some((w) => w.thu.iso === state.selectedWeekEnd);
    if (!state.selectedWeekEnd || !hasCurrent) {
      state.selectedWeekEnd = weeks[0].thu.iso;
    }
  } else {
    state.selectedWeekEnd = '';
  }

  // Clear previous report on new files until regenerated (or auto-regenerate if already showing)
  const hadReport = Boolean(state.lastReport);
  renderUploadState();
  renderWeekCard();

  if (addedDocx || addedExcel) {
    const parts = [];
    if (addedDocx) parts.push(`${addedDocx} 份日报 Word`);
    if (addedExcel) parts.push(`${addedExcel} 份补录 Excel`);
    showToast(`已导入 ${parts.join('、')}`);
    if (hadReport && state.dailies.length) {
      await runGenerate({ silent: true });
    }
  }
}

async function reparseAllDailiesForYear() {
  if (!state.dailies.length) return;
  const reparsed = [];
  for (const item of state.dailies) {
    try {
      const parsed = await parseDocxDaily(item.rawBuffer, item.file, {
        yearHint: state.yearHint,
        refDate: todayDate(),
        cfg: state.cfg,
      });
      reparsed.push({ ...item, ...parsed });
    } catch {
      reparsed.push(item);
    }
  }
  reparsed.sort((a, b) => a.day.ms - b.day.ms);
  state.dailies = reparsed;
  const weeks = detectCandidateWeeks(state.dailies);
  if (weeks.length) state.selectedWeekEnd = weeks[0].thu.iso;
  renderUploadState();
  renderWeekCard();
}

// ============================================================================
// UI Rendering
// ============================================================================

function getActiveWindow() {
  if (!state.selectedWeekEnd) return null;
  const we = parseIsoDate(state.selectedWeekEnd);
  if (!we) return null;
  const thu = thursdayOnOrBefore(we);
  return { fri: addDays(thu, -6), thu };
}

function renderUploadState() {
  const hasAny = state.dailies.length > 0 || state.excels.length > 0;
  els.btnClearFiles.classList.toggle('hidden', !hasAny);

  // Daily Word chips
  els.dailyListWrap.classList.toggle('hidden', state.dailies.length === 0);
  els.dailyCount.textContent = String(state.dailies.length);
  els.dailyChips.innerHTML = '';

  const win = getActiveWindow();
  const baselineIso = win ? addDays(win.fri, -1).iso : '';

  for (const item of state.dailies) {
    const chip = document.createElement('div');
    let cls = 'file-chip';
    let roleTag = `${item.rows.length}项`;
    if (win) {
      if (item.day.ms >= win.fri.ms && item.day.ms <= win.thu.ms) {
        cls += ' in-week';
      } else if (item.day.iso === baselineIso) {
        cls += ' baseline';
        roleTag = '上期基准';
      } else {
        cls += ' outside';
        roleTag = '本周外';
      }
    }
    chip.className = cls;
    chip.title = item.file;
    chip.innerHTML = `
      <span class="chip-badge">${dstrZh(item.day)}</span>
      <span class="chip-name"></span>
      <span class="chip-badge">${roleTag}</span>
      <button class="chip-remove" type="button" aria-label="移除">×</button>
    `;
    chip.querySelector('.chip-name').textContent = item.file;
    chip.querySelector('.chip-remove').onclick = () => {
      state.dailies = state.dailies.filter((d) => d.id !== item.id);
      if (!state.dailies.length) {
        state.selectedWeekEnd = '';
        state.lastReport = null;
        els.resultCard.classList.add('hidden');
      } else {
        const weeks = detectCandidateWeeks(state.dailies);
        if (!weeks.some((w) => w.thu.iso === state.selectedWeekEnd)) {
          state.selectedWeekEnd = weeks[0].thu.iso;
        }
      }
      renderUploadState();
      renderWeekCard();
    };
    els.dailyChips.appendChild(chip);
  }

  // Excel chips
  els.excelListWrap.classList.toggle('hidden', state.excels.length === 0);
  els.excelCount.textContent = String(state.excels.length);
  els.excelChips.innerHTML = '';

  for (const xl of state.excels) {
    const chip = document.createElement('div');
    chip.className = 'file-chip excel';
    chip.title = xl.file;
    chip.innerHTML = `
      <span class="chip-badge">Excel</span>
      <span class="chip-name"></span>
      <input type="date" class="chip-date-input" title="补录日期" />
      <button class="chip-remove" type="button" aria-label="移除">×</button>
    `;
    chip.querySelector('.chip-name').textContent = xl.file;
    const dateInput = chip.querySelector('.chip-date-input');
    if (xl.day) dateInput.value = xl.day.iso;
    dateInput.onchange = () => {
      xl.day = parseIsoDate(dateInput.value);
      renderWeekCard();
    };
    chip.querySelector('.chip-remove').onclick = () => {
      state.excels = state.excels.filter((x) => x.id !== xl.id);
      renderUploadState();
      renderWeekCard();
    };
    els.excelChips.appendChild(chip);
  }

  // Upload errors
  els.uploadErrors.classList.toggle('hidden', state.errors.length === 0);
  els.uploadErrors.innerHTML = '';
  for (const err of state.errors) {
    const div = document.createElement('div');
    div.className = 'alert-item';
    div.textContent = err;
    els.uploadErrors.appendChild(div);
  }
}

function renderWeekCard() {
  if (!state.dailies.length) {
    els.weekCard.classList.add('hidden');
    return;
  }
  els.weekCard.classList.remove('hidden');

  const weeks = detectCandidateWeeks(state.dailies);
  els.weekSelect.innerHTML = '';
  for (const w of weeks) {
    const opt = document.createElement('option');
    opt.value = w.thu.iso;
    opt.textContent = `${w.fri.m}.${w.fri.d} - ${w.thu.m}.${w.thu.d}（已传 ${w.count}/7 天）`;
    if (w.thu.iso === state.selectedWeekEnd) opt.selected = true;
    els.weekSelect.appendChild(opt);
  }
  if (state.selectedWeekEnd && !weeks.some((w) => w.thu.iso === state.selectedWeekEnd)) {
    const win = getActiveWindow();
    if (win) {
      const opt = document.createElement('option');
      opt.value = win.thu.iso;
      opt.textContent = `自定义：${win.fri.m}.${win.fri.d} - ${win.thu.m}.${win.thu.d}`;
      opt.selected = true;
      els.weekSelect.appendChild(opt);
    }
  }
  els.weekEndInput.value = state.selectedWeekEnd || '';

  const win = getActiveWindow();
  if (!win) return;

  const dailyByIso = new Map(state.dailies.map((d) => [d.day.iso, d]));
  const excelDays = new Set(state.excels.filter((x) => x.day).map((x) => x.day.iso));

  els.calendarStrip.innerHTML = '';
  let haveCount = 0;
  let crosses26 = false;
  for (let i = 0; i < 7; i++) {
    const d = addDays(win.fri, i);
    if (i > 0 && d.d === 26) crosses26 = true;
    const hasWord = dailyByIso.has(d.iso);
    const hasSupp = excelDays.has(d.iso);
    if (hasWord) haveCount++;

    const cell = document.createElement('div');
    let cls = 'day-cell ' + (hasWord ? 'ok' : (hasSupp ? 'supp' : 'miss'));
    if (d.d === 26) cls += ' split-mark';
    cell.className = cls;

    const dow = WEEKDAY_LABELS[new Date(d.ms).getUTCDay()];
    const statusTxt = hasWord ? '✓ 已传' : (hasSupp ? 'Excel补录' : '缺报');
    cell.innerHTML = `
      <span class="day-wk">周${dow}</span>
      <span class="day-num">${d.m}/${d.d}</span>
      <span class="day-st">${statusTxt}</span>
    `;
    els.calendarStrip.appendChild(cell);
  }

  const baselineIso = addDays(win.fri, -1).iso;
  const hasBaseline = dailyByIso.has(baselineIso);
  const metaParts = [
    `本周范围：<strong>${win.fri.iso}（周五）~ ${win.thu.iso}（周四）</strong>，已匹配 <strong>${haveCount}/7</strong> 天 Word 日报`,
  ];
  if (crosses26) metaParts.push('· 含 <strong>26 日换期</strong>，将自动拆分为两张周报表（中间空 3 行）');
  if (hasBaseline) metaParts.push(`· 已检测到上周四（${dstr(addDays(win.fri, -1))}）作上期末累计对账基准 ✓`);
  if (haveCount < 7) {
    metaParts.push('· 缺报日将自动结合已传单矿 Excel 与前后累计反推进尺（不臆造缺报矿异常原因）');
  }
  els.weekMeta.innerHTML = metaParts.join('<br/>');
}

async function runGenerate({ silent = false } = {}) {
  try {
    const report = computeWeeklyReport({
      dailies: state.dailies,
      excels: state.excels,
      weekEnd: state.selectedWeekEnd || null,
      cfg: state.cfg,
    });
    const xlsxBytes = await generateWeeklyXlsx(report);
    state.lastReport = report;
    state.lastXlsxBytes = xlsxBytes;

    renderResult(report);
    if (!silent) {
      els.resultCard.scrollIntoView({ behavior: 'smooth', block: 'start' });
      showToast('周报已生成，可直接预览或下载 Excel');
    }
  } catch (e) {
    showToast(e.message || '生成失败');
  }
}

function renderResult(report) {
  els.resultCard.classList.remove('hidden');
  els.resultFilename.textContent = report.fileName;

  // Check Web Share API file support (great on mobile Safari / Android Chrome!)
  let canShareFile = false;
  try {
    if (navigator.canShare && typeof File !== 'undefined') {
      const probe = new File([new Uint8Array([1])], report.fileName, {
        type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
      });
      canShareFile = navigator.canShare({ files: [probe] });
    }
  } catch {
    canShareFile = false;
  }
  els.btnShare.classList.toggle('hidden', !canShareFile);
  els.downloadActions.classList.toggle('has-share', canShareFile);

  // Audit box
  els.auditBox.innerHTML = '';
  const pushAudit = (cls, text) => {
    const div = document.createElement('div');
    div.className = `audit-line ${cls}`;
    div.textContent = text;
    els.auditBox.appendChild(div);
  };

  if (report.segments.length > 1) {
    pushAudit('audit-info', `本周跨越 26 日换期，已自动拆成 ${report.segments.length} 张表（Excel 中间空 ${report.cfg.gap_rows} 行）。`);
  }
  if (!report.cfg.regions.length) {
    pushAudit('audit-info', '当前为免配置自动模式：按各金矿自动生成「小计」与「公司合计」。如需生成「矿区合计」，可在底部导入 配置.json 或添加矿区分组。');
  }

  for (const s of report.segments) {
    const tag = report.segments.length > 1 ? `[${dstr(s.seg.d0)}-${dstr(s.seg.d1)}] ` : '';
    for (const sl of s.suppLogs) pushAudit('audit-info', `${tag}${sl}`);
    for (const note of s.summary.auditNotes) pushAudit('audit-info', `${tag}[补全] ${note}`);
    for (const warn of s.summary.reconcileWarns) pushAudit('audit-warn', `${tag}[核对提示] ${warn}`);
    if (s.summary.hasPrevBaseline && s.summary.reconcileWarns.length === 0) {
      pushAudit('audit-ok', `${tag}对账通过：全部 ${s.summary.projects.length} 项工程「本周完成 = 期末累计 - ${dstr(s.prevDay)}累计」完全一致 ✓`);
    } else if (s.summary.reconcileWarns.length === 0) {
      pushAudit('audit-ok', `${tag}汇总完成：共 ${s.summary.projects.length} 项工程，结算期 ${s.summary.periodDays} 天，剩余 ${s.summary.leftDays} 天 ✓`);
    }
  }

  // Render preview tables
  els.previewTables.innerHTML = '';
  for (let i = 0; i < report.segments.length; i++) {
    const { seg, summary, tableModel } = report.segments[i];
    const block = document.createElement('div');

    const head = document.createElement('div');
    head.className = 'seg-block-head';
    head.innerHTML = `
      <span class="seg-block-title">${tableModel.title}</span>
      <span class="seg-block-meta">结算期 ${seg.label}（${summary.periodDays}天） · 剩余 ${summary.leftDays} 天${summary.firstOfPeriod ? ' · 本期首段' : ''}</span>
    `;
    block.appendChild(head);

    const scroll = document.createElement('div');
    scroll.className = 'table-scroll';

    const tbl = document.createElement('table');
    tbl.className = 'report-table';
    tbl.innerHTML = `
      <thead>
        <tr class="tbl-title-row"><th colspan="12"></th></tr>
        <tr class="tbl-hdr-row">${HEADERS.map((h) => `<th>${h}</th>`).join('')}</tr>
      </thead>
      <tbody></tbody>
    `;
    tbl.querySelector('.tbl-title-row th').textContent = tableModel.title;
    const tbody = tbl.querySelector('tbody');

    for (const row of tableModel.rows) {
      const tr = document.createElement('tr');
      if (row.type === 'data') {
        const tdMine = row.groupPos === 0
          ? `<td${row.groupSize > 1 ? ` rowspan="${row.groupSize}"` : ''}>${escHtml(row.mine)}</td>`
          : '';
        tr.innerHTML = `
          ${tdMine}
          <td>${escHtml(row.name)}</td>
          <td class="col-num">${fmtNum(row.plan, 0)}</td>
          <td class="col-num">${fmtNum(row.d, 2)}</td>
          <td class="col-num">${fmtNum(row.week, 2)}</td>
          <td class="col-num">${fmtPct(row.f)}</td>
          <td class="col-num">${fmtNum(row.g, 2)}</td>
          <td class="col-num">${fmtNum(row.cum, 0)}</td>
          <td class="col-num">${fmtPct(row.i)}</td>
          <td class="col-num">${fmtNum(row.j, 0)}</td>
          <td class="col-num">${fmtNum(row.k, 2)}</td>
          <td class="col-reason">${escHtml(row.reasonTxt)}</td>
        `;
      } else {
        tr.className =
          row.type === 'mine_sub' ? 'row-sub' : (row.type === 'region_total' ? 'row-region' : 'row-company');
        tr.innerHTML = `
          <td colspan="2" class="col-label">${escHtml(row.label)}</td>
          <td class="col-num">${fmtNum(row.plan, 2)}</td>
          <td class="col-num">${fmtNum(row.d, 2)}</td>
          <td class="col-num">${fmtNum(row.week, 2)}</td>
          <td class="col-num">${fmtPct(row.f)}</td>
          <td class="col-num">${fmtNum(row.g, 2)}</td>
          <td class="col-num">${fmtNum(row.cum, 0)}</td>
          <td class="col-num">${fmtPct(row.i)}</td>
          <td class="col-num">${fmtNum(row.j, 0)}</td>
          <td class="col-num">${fmtNum(row.k, 2)}</td>
          <td></td>
        `;
      }
      tbody.appendChild(tr);
    }

    scroll.appendChild(tbl);
    block.appendChild(scroll);
    els.previewTables.appendChild(block);
  }
}

function escHtml(s) {
  return String(s ?? '')
    .replace(/&/g, '&amp;')
    .replace(/</g, '&lt;')
    .replace(/>/g, '&gt;')
    .replace(/"/g, '&quot;');
}

function downloadLastXlsx() {
  if (!state.lastXlsxBytes || !state.lastReport) return;
  const blob = new Blob([state.lastXlsxBytes], {
    type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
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

async function shareLastXlsx() {
  if (!state.lastXlsxBytes || !state.lastReport) return;
  try {
    const file = new File([state.lastXlsxBytes], state.lastReport.fileName, {
      type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    });
    await navigator.share({
      title: state.lastReport.fileName,
      files: [file],
    });
  } catch (e) {
    if (e?.name !== 'AbortError') {
      downloadLastXlsx();
    }
  }
}

// ============================================================================
// Local Config UI (Sanitized, localStorage only)
// ============================================================================

function renderConfigUI() {
  const regCount = state.cfg.regions.length;
  const mineCount = new Set(state.cfg.regions.flatMap((r) => r.mines)).size;
  const xlCount = Object.keys(state.cfg.mine_excel || {}).length;

  if (regCount || xlCount) {
    els.cfgStatus.textContent = `已启用本机配置：${regCount} 个矿区 / ${mineCount} 座金矿${xlCount ? ` / ${xlCount} 份补录规则` : ''}`;
  } else {
    els.cfgStatus.textContent = '未导入配置：自动按日报中的金矿生成「各矿小计 + 公司合计」';
  }

  els.regionList.innerHTML = '';
  els.regionEmpty.classList.toggle('hidden', regCount > 0);

  state.cfg.regions.forEach((reg, idx) => {
    const row = document.createElement('div');
    row.className = 'region-row';
    row.innerHTML = `
      <input type="text" class="input reg-name" placeholder="矿区名称" />
      <input type="text" class="input reg-mines" placeholder="下属金矿（用逗号或顿号分隔）" />
      <button type="button" class="btn btn-ghost danger btn-sm reg-del">删除</button>
    `;
    const nameIn = row.querySelector('.reg-name');
    const minesIn = row.querySelector('.reg-mines');
    nameIn.value = reg.name;
    minesIn.value = reg.mines.join('、');

    const sync = () => {
      const next = structuredClone(state.cfg);
      next.regions[idx] = {
        name: nameIn.value.trim() || `矿区${idx + 1}`,
        mines: minesIn.value
          .split(/[,，、;；\s]+/)
          .map((s) => s.trim())
          .filter(Boolean),
      };
      state.cfg = normalizeConfig(next);
      try {
        localStorage.setItem(STORAGE_KEY, JSON.stringify(state.cfg));
      } catch {
        // ignore
      }
      const rc = state.cfg.regions.length;
      const mc = new Set(state.cfg.regions.flatMap((r) => r.mines)).size;
      els.cfgStatus.textContent = `已启用本机配置：${rc} 个矿区 / ${mc} 座金矿`;
    };

    nameIn.onchange = sync;
    minesIn.onchange = sync;
    row.querySelector('.reg-del').onclick = () => {
      const next = structuredClone(state.cfg);
      next.regions.splice(idx, 1);
      saveStoredConfig(next);
    };
    els.regionList.appendChild(row);
  });
}

// ============================================================================
// Wire Events
// ============================================================================

if (isWeChatBrowser()) {
  els.wechatTip.classList.remove('hidden');
}
els.btnCloseWechatTip.onclick = () => els.wechatTip.classList.add('hidden');

els.btnPickDocx.onclick = () => {
  els.inputDocx.value = '';
  els.inputDocx.click();
};
els.btnPickExcel.onclick = () => {
  els.inputExcel.value = '';
  els.inputExcel.click();
};
els.inputDocx.onchange = (e) => handleFiles(e.target.files);
els.inputExcel.onchange = (e) => handleFiles(e.target.files);

els.btnClearFiles.onclick = () => {
  state.dailies = [];
  state.excels = [];
  state.errors = [];
  state.selectedWeekEnd = '';
  state.lastReport = null;
  state.lastXlsxBytes = null;
  els.resultCard.classList.add('hidden');
  renderUploadState();
  renderWeekCard();
  showToast('已清空全部文件');
};

// Drag & Drop (desktop + tablet)
['dragenter', 'dragover'].forEach((ev) => {
  els.dropZone.addEventListener(ev, (e) => {
    e.preventDefault();
    els.dropZone.classList.add('drag-over');
  });
});
['dragleave', 'drop'].forEach((ev) => {
  els.dropZone.addEventListener(ev, (e) => {
    e.preventDefault();
    els.dropZone.classList.remove('drag-over');
  });
});
els.dropZone.addEventListener('drop', (e) => {
  if (e.dataTransfer?.files?.length) handleFiles(e.dataTransfer.files);
});

els.weekSelect.onchange = () => {
  state.selectedWeekEnd = els.weekSelect.value;
  renderUploadState();
  renderWeekCard();
};

els.weekEndInput.onchange = () => {
  const d = parseIsoDate(els.weekEndInput.value);
  if (!d) return;
  const thu = thursdayOnOrBefore(d);
  state.selectedWeekEnd = thu.iso;
  if (thu.iso !== d.iso) {
    showToast(`已自动对齐到最近周四：${thu.iso}`);
  }
  renderUploadState();
  renderWeekCard();
};

els.yearInput.onchange = () => {
  const v = Number(els.yearInput.value);
  state.yearHint = Number.isInteger(v) && v >= 2020 && v <= 2099 ? v : null;
  reparseAllDailiesForYear();
};

els.btnGenerate.onclick = () => runGenerate();
els.btnDownload.onclick = () => downloadLastXlsx();
els.btnShare.onclick = () => shareLastXlsx();

// Config events
els.btnImportCfg.onclick = () => {
  els.inputCfg.value = '';
  els.inputCfg.click();
};
els.inputCfg.onchange = async (e) => {
  const f = e.target.files?.[0];
  if (!f) return;
  try {
    const parsed = JSON.parse(await f.text());
    saveStoredConfig(parsed);
    showToast('已保存配置到当前手机本地');
    if (state.lastReport && state.dailies.length) {
      await runGenerate({ silent: true });
    }
  } catch (err) {
    showToast(`配置文件格式错误：${err.message}`);
  }
};
els.btnExportCfg.onclick = () => {
  const blob = new Blob([JSON.stringify(state.cfg, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob);
  const a = document.createElement('a');
  a.href = url;
  a.download = '配置.json';
  document.body.appendChild(a);
  a.click();
  a.remove();
  setTimeout(() => URL.revokeObjectURL(url), 3000);
};
els.btnResetCfg.onclick = () => {
  saveStoredConfig(DEFAULT_CFG);
  showToast('已清空本机配置，恢复自动识别模式');
};
els.btnAddRegion.onclick = () => {
  const next = structuredClone(state.cfg);
  const discoveredMines = [...new Set(state.dailies.flatMap((d) => d.rows.map((r) => r.mine)))];
  const assigned = new Set(next.regions.flatMap((r) => r.mines));
  const unassigned = discoveredMines.filter((m) => !assigned.has(m));
  next.regions.push({
    name: `矿区${next.regions.length + 1}`,
    mines: unassigned,
  });
  saveStoredConfig(next);
};

// Initial render
renderConfigUI();
