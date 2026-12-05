/* ============================================================
   DataForge · Excel 数据工作台
   Vanilla JS 单页应用：状态、API、渲染、交互
   ============================================================ */
'use strict';

const $ = (sel, root = document) => root.querySelector(sel);
const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

const S = {
  page: 'import',
  dataset: null,
  profile: null,
  preview: null,
  columns: [],
  cleaning: null,
  cleanTypeMap: {},
  pivot: null,
  statsCatalog: null,
  statsMethod: null,
  statsHistory: [],
  optModels: [],
  optModel: null,
  optimizeResult: null,
  chartSuggestions: [],
  charts: [],
  themes: [],
  theme: 'ocean',
  model: { tables: [], relationships: [] },
  modelInfo: null,
  sqlResult: null,
  folder: null,
  settings: {},
  ai: null,
  docs: [],
  doc: null,
  loading: 0,
};

const PAGE_META = {
  import: ['WORKSPACE / 01', '数据导入', '从 CSV / Excel 开始，自动体检并建立可复用的数据流水线。'],
  p0: ['FOUNDATION / 02', '数据底座', '连接器、字段契约、质量规则、定时任务，构成企业数据流水线的底座。'],
  p1: ['SEMANTIC / 03', '语义层与版本', '指标字典统一口径，场景快照留住版本，治理中心控制脱敏与审计。'],
  clean: ['WORKSPACE / 04', '清洗处理', '保守自动清洗，所有步骤可审计、可回退。'],
  pivot: ['WORKSPACE / 05', '数据透视', '行、列、值三层自由组合，实时汇总业务数据。'],
  model: ['WORKSPACE / 06', '多表模型', '事实表 + 维表连接，自动生成 SQLite 数据库。'],
  stats: ['WORKSPACE / 07', '统计分析', '21 个方法，覆盖描述、检验、回归、降维、聚类与 A/B。'],
  optimize: ['WORKSPACE / 08', '优化模拟', '线性 / 整数 / 非线性规划，以及蒙特卡洛模拟。'],
  chart: ['WORKSPACE / 09', '可视化', '选字段 → 选图型 → 换主题，图表自动进入报告素材库。'],
  docs: ['WORKSPACE / 10', '文档理解', 'PDF / Word / PPT / Markdown 本地解析；可选 AI 问答。'],
  export: ['WORKSPACE / 11', '导出报告', '把当前分析组装成多 Sheet Excel 报告。'],
};

/* ------------------------------------------------------------ API */
async function api(url, opts = {}) {
  const init = { method: opts.method || 'GET', headers: {} };
  if (opts.body !== undefined) {
    if (opts.form) {
      init.body = opts.body;
    } else {
      init.headers['Content-Type'] = 'application/json';
      init.body = JSON.stringify(opts.body);
    }
  }
  const res = await fetch(url, init);
  let data = {};
  try { data = await res.json(); } catch (_) { /* ignore */ }
  if (!res.ok || data.ok === false) {
    throw new Error(data.error || `请求失败（HTTP ${res.status}）`);
  }
  return data;
}

let toastTimer = null;
function toast(message, type = '') {
  const el = $('#toast');
  el.textContent = message;
  el.className = `toast show ${type}`;
  clearTimeout(toastTimer);
  toastTimer = setTimeout(() => { el.className = 'toast'; }, 3200);
}

function setLoading(on, text = '处理中…') {
  if (on) S.loading += 1; else S.loading = Math.max(0, S.loading - 1);
  const el = $('#loading');
  $('#loadingText').textContent = text;
  el.classList.toggle('hidden', S.loading <= 0);
}

async function busy(text, fn) {
  setLoading(true, text);
  try { return await fn(); }
  finally { setLoading(false); }
}

/* ------------------------------------------------------------ 工具 */
function esc(v) {
  return String(v ?? '').replace(/[&<>"']/g, ch => (
    { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[ch]
  ));
}

function fmtNum(v, digits = 4) {
  if (v === null || v === undefined || v === '') return '—';
  if (typeof v !== 'number' || !Number.isFinite(v)) return esc(v);
  const abs = Math.abs(v);
  if (abs >= 1e9) return `${(v / 1e9).toFixed(2)}B`;
  if (abs >= 1e6) return `${(v / 1e6).toFixed(2)}M`;
  if (abs >= 10000) return `${(v / 1000).toFixed(1)}K`;
  return new Intl.NumberFormat('zh-CN', { maximumFractionDigits: digits }).format(v);
}

function fmtPct(v, digits = 1) {
  if (v === null || v === undefined || Number.isNaN(Number(v))) return '—';
  return `${Number(v).toFixed(digits)}%`;
}

function kindLabel(kind) {
  return ({ numeric: '数值', date: '日期', text: '文本', category: '分类' })[kind] || kind || '—';
}

function tableHTML(tbl, opts = {}) {
  if (!tbl || !tbl.columns || !tbl.columns.length) {
    return `<div class="empty">${esc(opts.empty || '暂无数据')}</div>`;
  }
  const rows = tbl.rows || [];
  const head = tbl.columns.map(c => `<th>${esc(c)}</th>`).join('');
  if (!rows.length) {
    return `<div class="table-wrap ${opts.wrapClass || ''}"><table class="data-table"><thead><tr>${head}</tr></thead><tbody><tr><td colspan="${tbl.columns.length}"><div class="empty">没有记录</div></td></tr></tbody></table></div>`;
  }
  const body = rows.map(row => {
    const tds = row.map((v, i) => {
      const numeric = typeof v === 'number' && Number.isFinite(v);
      const cls = `${numeric ? 'num' : ''} ${i === 0 && opts.rowHead ? 'row-head' : ''}`.trim();
      let content;
      if (v === null || v === undefined || v === '') {
        content = '<span class="empty-cell">—</span>';
      } else if (numeric) {
        content = fmtNum(v);
      } else {
        const text = String(v);
        content = esc(text.length > 80 ? `${text.slice(0, 80)}…` : text);
      }
      return `<td class="${cls}" title="${esc(v ?? '')}">${content}</td>`;
    }).join('');
    return `<tr>${tds}</tr>`;
  }).join('');
  return `<div class="table-wrap ${opts.wrapClass || ''}"><table class="data-table"><thead><tr>${head}</tr></thead><tbody>${body}</tbody></table></div>`;
}

function metricsHTML(metrics, compact = false) {
  if (!metrics || !metrics.length) return '';
  return `<div class="metric-row">${metrics.map(m => {
    let value = m.value;
    if (typeof value === 'number') value = fmtNum(value);
    else if (value === null || value === undefined || value === '') value = '—';
    else value = esc(value);
    return `<div class="metric"><small>${esc(m.label || '')}</small><b>${value}${m.unit ? `<span> ${esc(m.unit)}</span>` : ''}</b></div>`;
  }).join('')}</div>`;
}

function emptyInto(selector, text) {
  const el = $(selector);
  if (el) el.innerHTML = `<div class="empty">${esc(text)}</div>`;
}

function scrollTop() { window.scrollTo({ top: 0, behavior: 'smooth' }); }

/* ------------------------------------------------------------ 导航 */
function goPage(name, opts = {}) {
  if (!PAGE_META[name]) return;
  S.page = name;
  $$('.page').forEach(p => p.classList.toggle('active', p.id === `page-${name}`));
  $$('.nav-item').forEach(b => b.classList.toggle('active', b.dataset.page === name));
  const meta = PAGE_META[name];
  $('#pageEyebrow').textContent = meta[0];
  $('#pageTitle').textContent = meta[1];
  $('#pageSub').textContent = meta[2];
  localStorage.setItem('df.page', name);
  if (name === 'export') renderExportSummary();
  if (name === 'docs') renderDocs();
  if (name === 'p0' && window.P0) window.P0.show();
  if (name === 'p1' && window.P1) window.P1.show();
  if (!opts.noScroll) scrollTop();
}

function updateMini() {
  if (!S.dataset) {
    $('#miniName').textContent = '尚未导入';
    $('#miniMeta').textContent = 'CSV / XLSX · 最大 120MB';
    return;
  }
  $('#miniName').textContent = S.dataset.name || '数据集';
  $('#miniMeta').textContent = `${S.dataset.rows} 行 × ${S.dataset.columns} 列 · ${S.dataset.source === 'sample' ? '行业样例' : S.dataset.source === 'cleaned' ? '清洗结果' : S.dataset.source === 'model' ? '模型结果' : '本地上传'}`;
}

/* ------------------------------------------------------------ 数据集导入 */
function applyDataset(data, opts = {}) {
  S.dataset = data.dataset;
  S.profile = data.profile || null;
  S.preview = data.preview || null;
  S.columns = data.columns || [];
  S.cleaning = data.cleaning || null;
  S.chartSuggestions = data.chart_suggestions || [];
  S.cleanTypeMap = {};
  S.pivot = null;
  S.statsHistory = [];
  S.optimizeResult = null;
  S.charts = [];
  S.sqlResult = null;
  S.modelInfo = null;
  S.sqlite = null;

  updateMini();
  renderProfile();
  renderFields();
  renderCleanResult(data);
  renderPivotEmpty();
  renderStatsForm();
  emptyInto('#statsResult', '选择方法并运行，结果、解释与图表会显示在这里');
  emptyInto('#optResult', '选择模型并求解');
  renderStatsHistory();
  renderChartSuggestions();
  renderChartGallery();
  renderModelSummary(null);
  renderExportSummary();
  localStorage.setItem('df.dataset', S.dataset.id);
  if (window.P0) window.P0.onDataset(S.dataset);
  if (window.P1) window.P1.onDataset(S.dataset);
  if (!opts.silent) {
    $('#importSummary').classList.remove('hidden');
  }
}

function renderProfile() {
  if (!S.profile || !S.dataset) return;
  const p = S.profile;
  const score = Number(p.quality_score || 0);
  const ring = $('#qualityRing');
  ring.style.setProperty('--p', Math.max(0, Math.min(100, score)));
  ring.style.setProperty('--ring-color', score >= 90 ? 'var(--ok)' : score >= 75 ? 'var(--accent)' : score >= 60 ? 'var(--warn)' : 'var(--danger)');
  $('#qualityScore').textContent = score.toFixed(1);
  $('#qualityGrade').textContent = p.grade || '—';
  $('#qualityHint').textContent = `${(p.issues || []).length} 项质量提示 · ${(p.suggestions || []).length} 条清洗建议`;
  $('#kpiRows').textContent = fmtNum(p.rows);
  $('#kpiCols').textContent = `${S.columns.length} 列 · ${(p.columns || []).length} 个字段画像`;
  $('#kpiMissing').textContent = fmtNum(p.missing_cells);
  $('#kpiMissingPct').textContent = `${fmtPct(p.missing_pct, 2)} 的单元格`;
  $('#kpiDup').textContent = fmtNum(p.duplicate_rows);
  $('#kpiDupPct').textContent = `${fmtPct(p.duplicate_pct, 2)} 的记录`;
  $('#issueCount').textContent = `${(p.issues || []).length} 项`;

  const issues = p.issues || [];
  $('#issueList').innerHTML = issues.length ? issues.map(it => {
    const lvl = it.level === 'high' ? 'high' : it.level === 'info' ? 'low' : '';
    return `<div class="issue-row"><span class="issue-dot ${lvl}"></span><div class="issue-body"><b>${esc(it.type || '提示')}${it.count ? ` · ${esc(it.count)}` : ''}</b><small>${esc(it.message || '')}</small></div></div>`;
  }).join('') : `<div class="issue-empty">未发现明显质量问题，可以直接开始分析。</div>`;

  $('#suggestList').innerHTML = (p.suggestions || []).map(s => `<span class="suggest-chip">${esc(s.label || s.action || '')}</span>`).join('');

  const rows = (p.columns || []).map(c => {
    let range = '—';
    if (c.kind === 'numeric') range = `${fmtNum(c.min)} ~ ${fmtNum(c.max)}`;
    else if (c.kind === 'date') range = `${esc(c.min || '')} ~ ${esc(c.max || '')}`;
    else if (c.top_values && c.top_values.length) range = c.top_values.slice(0, 3).map(v => `${esc(v.value)}(${v.count})`).join(' / ');
    const mixed = c.mixed_type ? ` <span class="badge warn">混合</span>` : '';
    return [c.column, `${kindLabel(c.kind)}${mixed}`, `${fmtNum(c.missing)} <span class="hint">${fmtPct(c.missing_pct, 1)}</span>`, fmtNum(c.unique), range];
  });
  $('#columnTable').innerHTML = `<table class="data-table"><thead><tr><th>字段</th><th>类型</th><th>缺失</th><th>唯一值</th><th>范围 / Top 值</th></tr></thead><tbody>${rows.map(r => `<tr>${r.map((v, i) => `<td class="${i === 0 ? 'row-head' : ''}">${v}</td>`).join('')}</tr>`).join('')}</tbody></table>`;
  $('#previewHint').textContent = `共 ${S.preview ? S.preview.row_count : 0} 行 · 预览前 ${S.preview ? Math.min(80, S.preview.rows.length) : 0} 行`;
  $('#previewTable').innerHTML = tableHTML(S.preview, { wrapClass: 'tall', empty: '暂无预览' });
}

function fillSelect(el, items, selected = null) {
  if (!el) return;
  const values = items.map(it => typeof it === 'string' ? { value: it, label: it } : it);
  const prev = selected !== null ? selected : Array.from(el.selectedOptions).map(o => o.value).filter(v => v !== '');
  el.innerHTML = values.map(it => `<option value="${esc(it.value)}">${esc(it.label)}</option>`).join('');
  const valid = new Set(values.map(v => v.value));
  const keep = prev.filter(v => valid.has(v));
  Array.from(el.options).forEach(o => { o.selected = keep.includes(o.value); });
}

function renderFields() {
  const names = S.columns.map(c => c.name);
  const numeric = S.columns.filter(c => c.kind === 'numeric').map(c => c.name);
  const dates = S.columns.filter(c => c.kind === 'date').map(c => c.name);
  const cats = S.columns.filter(c => c.kind !== 'numeric').map(c => c.name);

  const rowDefault = cats.length ? [cats[0]] : (names[0] ? [names[0]] : []);
  const colDefault = cats.length > 1 ? [cats[1]] : [];
  fillSelect($('#pivotRows'), names, rowDefault);
  fillSelect($('#pivotCols'), names, colDefault);
  fillSelect($('#pivotValues'), numeric.length ? numeric : names, numeric.length ? [numeric[0]] : []);

  fillSelect($('#chartX'), names, cats.length ? [cats[0]] : (names[0] ? [names[0]] : []));
  fillSelect($('#chartY'), numeric.length ? numeric : names, numeric.length ? [numeric[0]] : []);
  fillSelect($('#chartGroup'), cats, []);

  $('#pivotGrain').value = '';
  $('#cleanStatus').textContent = '等待运行';
  renderCleanTypes();
}

function renderCleanTypes() {
  const cols = (S.profile && S.profile.columns) || [];
  // 只展示真正需要处理的列：混合类型列，以及自动方案已明确要求转换的列。
  // 不再把所有低基数文本列都列出来，避免用户误以为这些文本列应转成数值。
  const candidates = cols.filter(c =>
    c.mixed_type || Object.prototype.hasOwnProperty.call(S.cleanTypeMap || {}, c.column)
  ).slice(0, 18);
  // 自动方案里出现、但 profile 未返回的列也补上，防止配置被 UI 静默丢弃。
  const shown = new Set(candidates.map(c => c.column));
  Object.keys(S.cleanTypeMap || {}).forEach(col => {
    if (!shown.has(col)) {
      const p = cols.find(c => c.column === col);
      candidates.push(p || { column: col, kind: 'text', unique: 0 });
      shown.add(col);
    }
  });
  candidates.splice(18);
  const box = $('#cleanTypeChips');
  if (!candidates.length) {
    box.innerHTML = '<span class="hint">未发现需要强制转换的混合类型字段；需要时可在高级 JSON 中配置 type_convert。</span>';
    return;
  }
  box.innerHTML = candidates.map(c => {
    const kind = c.mixed_type ? 'numeric' : (S.cleanTypeMap[c.column] || '');
    const selected = !!S.cleanTypeMap[c.column];
    const label = selected ? (kind === 'datetime' ? '日期' : '数值') : '转数值';
    return `<button type="button" class="chip ${selected ? 'selected' : ''}" data-col="${esc(c.column)}" data-kind="${esc(kind || 'numeric')}" title="点击切换类型转换">
      <b>${esc(label)}</b>${esc(c.column)}
    </button>`;
  }).join('');
}

/* ------------------------------------------------------------ 导入 / 样例 */
async function loadSample(file) {
  try {
    await busy('正在读取样例…', async () => {
      const data = await api('/api/sample', { method: 'POST', body: { file } });
      applyDataset(data);
      goPage('import');
      toast(`已导入「${data.dataset.name}」：${data.dataset.rows} 行`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

async function loadSamplePack(pack) {
  try {
    await busy('正在加载多表样例并自动建模…', async () => {
      const data = await api('/api/sample/pack', { method: 'POST', body: { pack } });
      applyDataset(data);
      S.modelInfo = data.model;
      S.model.tables = (data.model?.tables || [])
        .map(t => ({ id: '', name: t.name, rows: t.rows, columns: t.columns || [] }))
        .sort((a, b) => (b.rows || 0) - (a.rows || 0));
      S.model.relationships = data.model?.relationships || [];
      S.sqlite = data.model?.sqlite;
      if ($('#sqlPath')) $('#sqlPath').value = data.model?.sqlite || '';
      renderModelTables();
      renderRelations();
      renderModelSummary(data.model, data.model?.schema);
      if ($('#sqlInput')) $('#sqlInput').value = `SELECT * FROM ${quoteIdent(S.model.tables[0]?.name || 'sales')} LIMIT 100`;
      goPage('model');
      toast(`已加载「${data.dataset.name}」：${S.model.tables.length} 张表、${S.model.relationships.length} 条关系`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

async function uploadFile(file) {
  if (!file) return;
  const form = new FormData();
  form.append('file', file);
  try {
    await busy(`正在解析 ${file.name}…`, async () => {
      const data = await api('/api/upload', { method: 'POST', form: true, body: form });
      applyDataset(data);
      goPage('import');
      const extra = data.sheets && data.sheets.length > 1 ? `（已读取第一个工作表，共 ${data.sheets.length} 个）` : '';
      toast(`已导入 ${data.dataset.name}${extra}`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

const TABLE_EXT = ['csv', 'tsv', 'txt', 'xlsx', 'xlsm', 'xls'];
const DOC_EXT = ['pdf', 'docx', 'pptx', 'md'];

function extOf(name) {
  return String(name || '').split('.').pop().toLowerCase();
}

function isTableFile(file) { return TABLE_EXT.includes(extOf(file.name)); }
function isDocFile(file) { return DOC_EXT.includes(extOf(file.name)); }

function readEntryFile(entry, prefix = '') {
  return new Promise((resolve, reject) => {
    entry.file(file => {
      try { file._relpath = `${prefix}${file.name}`; } catch (_) { /* ignore */ }
      resolve(file);
    }, reject);
  });
}

async function readDirectoryEntries(reader) {
  const out = [];
  for (;;) {
    const batch = await new Promise((resolve, reject) => reader.readEntries(resolve, reject));
    if (!batch.length) break;
    out.push(...batch);
  }
  return out;
}

async function walkEntry(entry, prefix = '') {
  if (!entry) return [];
  if (entry.isFile) {
    return [await readEntryFile(entry, prefix)];
  }
  if (!entry.isDirectory) return [];
  const reader = entry.createReader();
  const children = await readDirectoryEntries(reader);
  const files = [];
  for (const child of children) {
    files.push(...await walkEntry(child, `${prefix}${entry.name}/`));
  }
  return files;
}

async function filesFromDataTransfer(dt) {
  const items = Array.from(dt.items || []);
  const entries = items.map(it => it.webkitGetAsEntry ? it.webkitGetAsEntry() : null).filter(Boolean);
  if (!entries.length) return Array.from(dt.files || []);
  const files = [];
  for (const entry of entries) files.push(...await walkEntry(entry));
  return files;
}

async function handleImportDrop(e) {
  const dt = e.dataTransfer;
  if (!dt) return;
  const files = await filesFromDataTransfer(dt);
  if (!files.length) return;
  if (files.length > 1 || files.some(f => String(f._relpath || '').includes('/'))) {
    importFolderFiles(files);
  } else if (isDocFile(files[0])) {
    uploadDocs(files);
  } else {
    uploadFile(files[0]);
  }
}

async function importFolderFiles(files) {
  const list = Array.from(files || []).filter(Boolean);
  if (!list.length) { toast('没有可导入的文件', 'error'); return; }
  const form = new FormData();
  const paths = [];
  list.forEach(f => {
    form.append('files', f, f.name);
    paths.push(f._relpath || f.webkitRelativePath || f.name);
  });
  form.append('paths', JSON.stringify(paths));
  try {
    await busy(`正在扫描 ${list.length} 个文件…`, async () => {
      const data = await api('/api/folder/import', { method: 'POST', form: true, body: form });
      handleFolderResult(data);
    });
  } catch (e) { toast(e.message, 'error'); }
}

function loadFolderIntoModel(data) {
  S.model.tables = (data.tables || [])
    .map(t => ({ id: t.id, name: t.name, rows: t.rows, columns: t.columns || [] }))
    .sort((a, b) => (b.rows || 0) - (a.rows || 0));
  S.model.relationships = data.relationships || [];
  S.modelInfo = null;
  S.sqlite = '';
  if ($('#sqlPath')) $('#sqlPath').value = '';
  renderModelTables();
  renderRelations();
  renderModelSummary(null);
}

function handleFolderResult(data) {
  S.folder = data;
  const tables = data.tables || [];
  const docs = data.docs || [];
  renderFolderResult('#folderResult', data);
  $('#folderResult')?.classList.remove('hidden');
  if (docs.length) loadDocs();
  if (tables.length > 1) {
    loadFolderIntoModel(data);
    toast(`已识别 ${tables.length} 张表、${data.relationships?.length || 0} 条关系，可一键建模`, 'ok');
  } else if (tables.length === 1 && !docs.length) {
    openTableDataset(tables[0].id);
  } else if (docs.length) {
    toast(`已导入 ${docs.length} 份文档`, 'ok');
    goPage('docs');
  }
  if (tables.length > 1) goPage('model');
}

function renderFolderResult(selector, data) {
  const el = $(selector);
  if (!el) return;
  const tables = data.tables || [];
  const docs = data.docs || [];
  const rels = data.relationships || [];
  el.innerHTML = `
    <div class="folder-summary">
      <div><b>${tables.length}</b><span>数据表</span></div>
      <div><b>${docs.length}</b><span>文档</span></div>
      <div><b>${rels.length}</b><span>自动关系</span></div>
      <div class="folder-path" title="${esc(data.root || '')}">${esc(data.root || '本次拖入')}</div>
    </div>
    ${tables.length ? `<div class="folder-tags">${tables.map(t => `<span class="tag">${esc(t.name)} · ${t.rows} 行</span>`).join('')}</div>` : ''}
    ${docs.length ? `<div class="folder-tags">${docs.map(d => `<span class="tag doc">${esc(d.name)} · ${d.chars} 字</span>`).join('')}</div>` : ''}
    <div class="row-actions">
      ${tables.length === 1 ? `<button class="btn soft sm" data-folder-open="${tables[0].id}">打开数据表</button>` : ''}
      ${tables.length > 1 ? `<button class="btn primary sm" data-folder-model>一键建立多表模型</button>` : ''}
      ${docs.length ? `<button class="btn soft sm" data-folder-docs>查看文档</button>` : ''}
    </div>
    ${(data.errors || []).length ? `<div class="folder-errors">${data.errors.map(esc).join('<br>')}</div>` : ''}`;
  $$('[data-folder-open]', el).forEach(b => b.addEventListener('click', () => openTableDataset(b.dataset.folderOpen)));
  $$('[data-folder-model]', el).forEach(b => b.addEventListener('click', autoModelFromFolder));
  $$('[data-folder-docs]', el).forEach(b => b.addEventListener('click', () => goPage('docs')));
}

async function openTableDataset(id) {
  try {
    const data = await api(`/api/dataset/${id}`);
    applyDataset(data);
    goPage('import');
    toast(`已打开「${data.dataset.name}」`, 'ok');
  } catch (e) { toast(e.message, 'error'); }
}

async function autoModelFromFolder() {
  const source = (S.folder?.tables || []).length >= 2 ? S.folder.tables : S.model.tables;
  const tables = source.map(t => ({ id: t.id, name: t.name })).filter(t => t.id);
  if (tables.length < 2) {
    toast('至少需要两张已加载的数据表；可先拖入文件夹或模型页上传', 'error');
    return;
  }
  try {
    await busy('正在推断关系并建模…', async () => {
      const data = await api('/api/model/auto', {
        method: 'POST', body: { tables, name: S.folder?.root ? `${S.folder.root.split(/[\\/]/).pop()} 自动模型` : '自动建模结果' },
      });
      applyDataset(data);
      S.modelInfo = data.model;
      S.model.tables = (data.model?.tables || [])
        .map(t => ({ id: '', name: t.name, rows: t.rows, columns: t.columns || [] }))
        .sort((a, b) => (b.rows || 0) - (a.rows || 0));
      S.model.relationships = data.model?.relationships || [];
      S.sqlite = data.model?.sqlite;
      $('#sqlPath').value = data.model?.sqlite || '';
      renderModelTables();
      renderRelations();
      renderModelSummary(data.model);
      if ((data.model?.relationships || []).length) {
        $('#sqlInput').value = `SELECT * FROM ${quoteIdent(S.model.tables[0]?.name || 'sales')} LIMIT 100`;
        goPage('model');
        toast('自动建模完成', 'ok');
      } else {
        toast(data.message || '未识别到关系，请手动添加', 'error');
      }
    });
  } catch (e) { toast(e.message, 'error'); }
}

function quoteIdent(name) {
  return `"${String(name || '').replace(/"/g, '""')}"`;
}

/* ------------------------------------------------------------ 工作路径 */
async function loadSettings() {
  try {
    const data = await api('/api/settings');
    S.settings = data.settings || {};
    S.ai = data.ai || null;
    updatePathLabel();
    renderAI();
  } catch (_) { /* older server */ }
}

async function loadDesktop() {
  try {
    const d = await api('/api/desktop/info');
    S.desktop = d;
    const btn = $('#excelBtn');
    if (!btn) return;
    if (d.desktop && d.template_exists) {
      btn.classList.remove('hidden');
      btn.title = d.excel_installed ? '打开配套 Excel 工作簿' : '未检测到 Excel，点击仍可尝试打开';
    } else {
      btn.classList.add('hidden');
    }
  } catch (_) {
    $('#excelBtn')?.classList.add('hidden');
  }
}

async function openExcelTemplate() {
  try {
    await api('/api/desktop/open-template', { method: 'POST' });
    toast('已调用 Excel 打开配套模板');
  } catch (e) { toast(e.message, 'error'); }
}

function updatePathLabel() {
  const p = S.settings?.work_path || '';
  const el = $('#pathLabel');
  if (el) el.textContent = p ? (p.split(/[\\/]/).filter(Boolean).pop() || '工作路径') : '设置工作路径';
  const btn = $('#pathBtn');
  if (btn) btn.title = p ? `工作路径：${p}` : '设置工作路径并扫描文件夹';
}

async function openPathModal() {
  await loadSettings();
  $('#pathInput').value = S.settings?.work_path || '';
  $('#pathStatus').textContent = S.settings?.work_path ? `当前：${S.settings.work_path}` : '尚未设置工作路径';
  $('#pathResult').classList.add('hidden');
  $('#pathModal').classList.remove('hidden');
}

async function saveWorkPath() {
  const path = $('#pathInput').value.trim();
  if (!path) { toast('请输入文件夹路径', 'error'); return; }
  try {
    const data = await api('/api/settings', { method: 'POST', body: { work_path: path } });
    S.settings = data.settings || {};
    updatePathLabel();
    $('#pathStatus').textContent = `当前：${S.settings.work_path}`;
    toast('工作路径已保存', 'ok');
  } catch (e) { toast(e.message, 'error'); }
}

async function browseWorkPath() {
  try {
    await busy('正在打开目录选择器…', async () => {
      const data = await api('/api/settings/browse', { method: 'POST', body: {} });
      S.settings = data.settings || S.settings;
      $('#pathInput').value = data.path || '';
      updatePathLabel();
      $('#pathStatus').textContent = `当前：${data.path}`;
    });
  } catch (e) { toast(e.message, 'error'); }
}

async function scanWorkPath() {
  const path = $('#pathInput').value.trim() || S.settings?.work_path;
  if (!path) { toast('请先设置工作路径', 'error'); return; }
  try {
    await busy('正在扫描文件夹…', async () => {
      const data = await api('/api/folder/scan', { method: 'POST', body: { path } });
      S.settings.work_path = path;
      updatePathLabel();
      renderFolderResult('#pathResult', data);
      $('#pathResult').classList.remove('hidden');
      S.folder = data;
      if ((data.tables || []).length > 1) {
        loadFolderIntoModel(data);
        goPage('model');
      } else if ((data.tables || []).length === 1 && !(data.docs || []).length) {
        openTableDataset(data.tables[0].id);
      }
      if ((data.docs || []).length) loadDocs();
      toast(`扫描完成：${(data.tables || []).length} 张表、${(data.docs || []).length} 份文档`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

/* ------------------------------------------------------------ 文档理解 */
function renderAI() {
  const chip = $('#aiChip');
  if (!chip) return;
  const on = !!S.ai?.configured;
  chip.textContent = on ? `AI 已接入 · ${S.ai.model || ''}` : '本地模式 · 可选接入 AI';
  chip.classList.toggle('on', on);
  const hint = $('#docAiHint');
  if (hint) hint.textContent = on ? 'AI 问答已启用' : '未配置 AI 时使用本地检索摘要';
}

async function loadDocs() {
  try {
    const data = await api('/api/docs');
    S.docs = data.docs || [];
    S.ai = data.ai || S.ai;
    renderAI();
    renderDocs();
  } catch (e) { toast(e.message, 'error'); }
}

function renderDocs() {
  const list = $('#docList');
  if (!list) return;
  $('#docCount').textContent = `${S.docs.length} 份`;
  if (!S.docs.length) {
    list.innerHTML = '<div class="empty">导入后显示文档</div>';
    return;
  }
  list.innerHTML = S.docs.map(d => `
    <button class="doc-item ${S.doc?.id === d.id ? 'active' : ''}" data-doc="${esc(d.id)}">
      <span class="doc-icon">${esc((d.ext || 'doc').replace('.', '').toUpperCase())}</span>
      <span class="doc-copy"><b>${esc(d.name)}</b><small>${d.pages || 1} 页 · ${d.chars || 0} 字</small></span>
    </button>`).join('');
  $$('[data-doc]', list).forEach(b => b.addEventListener('click', () => selectDoc(b.dataset.doc)));
  if (!S.doc || !S.docs.some(d => d.id === S.doc.id)) {
    selectDoc(S.docs[0].id);
  }
}

async function selectDoc(id) {
  try {
    const data = await api(`/api/doc/${id}`);
    S.doc = data.doc;
    renderDocs();
    const d = S.doc;
    $('#docTitle').textContent = d.name;
    $('#docMeta').textContent = `${d.pages || 1} 页 · ${d.chars || 0} 字 · ${(d.ext || '').replace('.', '').toUpperCase()}`;
    const pages = d.pages_text?.length ? d.pages_text : [d.text || d.preview || ''];
    let total = 0;
    const blocks = [];
    pages.forEach((text, i) => {
      const left = 14000 - total;
      if (left <= 0) return;
      const chunk = String(text || '').slice(0, left);
      total += chunk.length;
      blocks.push(`<div class="doc-page"><span class="page-no">P${i + 1}</span><p>${esc(chunk)}</p></div>`);
    });
    $('#docText').innerHTML = blocks.join('') || '<div class="empty big">文档没有可显示的正文</div>';
    $('#docAnswer').innerHTML = '<div class="empty">答案会显示在这里，并标注来源页/段落。</div>';
  } catch (e) { toast(e.message, 'error'); }
}

async function uploadDocs(files) {
  const list = Array.from(files || []).filter(f => isDocFile(f));
  if (!list.length) { toast('请选择 PDF / DOCX / PPTX / MD 文件', 'error'); return; }
  const form = new FormData();
  list.forEach(f => form.append('files', f, f.name));
  try {
    await busy(`正在解析 ${list.length} 份文档…`, async () => {
      const data = await api('/api/doc/upload', { method: 'POST', form: true, body: form });
      toast(`已解析 ${(data.docs || []).length} 份文档`, 'ok');
      await loadDocs();
      if ((data.docs || []).length) {
        S.doc = null;
        await selectDoc(data.docs[0].id);
        goPage('docs');
      }
    });
  } catch (e) { toast(e.message, 'error'); }
}

async function askDoc() {
  const q = $('#docQuestion').value.trim();
  if (!S.doc) { toast('请先选择文档', 'error'); return; }
  if (!q) { toast('请输入问题', 'error'); return; }
  const box = $('#docAnswer');
  box.innerHTML = '<div class="empty">正在阅读文档…</div>';
  try {
    const data = await api('/api/doc/ask', { method: 'POST', body: { doc_id: S.doc.id, question: q } });
    const a = data.answer || {};
    const mode = a.mode === 'ai' ? 'AI 回答' : '本地检索';
    const sources = (a.sources || []).map(s => `<div class="source"><b>P${s.page || 1}</b><span>${esc(s.text || '')}</span></div>`).join('');
    box.innerHTML = `<div class="answer-head"><span class="tag">${mode}</span>${a.notice ? `<small>${esc(a.notice)}</small>` : ''}</div>
      <div class="answer-body">${esc(a.answer || '没有生成答案').replace(/\n/g, '<br>')}</div>
      ${sources ? `<div class="answer-sources"><h4>来源</h4>${sources}</div>` : ''}`;
  } catch (e) {
    box.innerHTML = `<div class="empty">${esc(e.message)}</div>`;
  }
}

/* ------------------------------------------------------------ 清洗 */
function setCleanSwitches(config) {
  $$('#cleanSwitches input[data-clean]').forEach(input => {
    const key = input.dataset.clean;
    input.checked = !!config[key];
  });
}

async function autoClean() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  try {
    const data = await api('/api/clean/auto', { method: 'POST', body: { dataset_id: S.dataset.id } });
    setCleanSwitches(data.config || {});
    S.cleanTypeMap = Object.assign({}, data.config.type_convert || {});
    $('#cleanJson').value = JSON.stringify(data.config || {}, null, 2);
    renderCleanTypes();
    toast('已生成保守清洗方案，可逐项调整后应用', 'ok');
  } catch (e) { toast(e.message, 'error'); }
}

function buildCleanConfig() {
  const cfg = {
    normalize_headers: !!$('#cleanSwitches input[data-clean="normalize_headers"]').checked,
    trim_text: !!$('#cleanSwitches input[data-clean="trim_text"]').checked,
    empty_to_nan: !!$('#cleanSwitches input[data-clean="empty_to_nan"]').checked,
    drop_empty_rows: !!$('#cleanSwitches input[data-clean="drop_empty_rows"]').checked,
    drop_empty_cols: true,
    drop_duplicates: !!$('#cleanSwitches input[data-clean="drop_duplicates"]').checked,
    type_convert: {},
  };
  $$('#cleanTypeChips .chip.selected').forEach(chip => {
    cfg.type_convert[chip.dataset.col] = chip.dataset.kind || 'numeric';
  });
  const raw = $('#cleanJson').value.trim();
  if (raw) {
    try {
      const adv = JSON.parse(raw);
      ['drop_columns', 'missing', 'outliers', 'filter', 'replace'].forEach(key => {
        if (adv[key] !== undefined) cfg[key] = adv[key];
      });
    } catch (_) {
      throw new Error('高级 JSON 格式不合法，请检查后再运行');
    }
  }
  return cfg;
}

async function runClean() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  let cfg;
  try { cfg = buildCleanConfig(); } catch (e) { toast(e.message, 'error'); return; }
  try {
    await busy('正在执行清洗流水线…', async () => {
      const data = await api('/api/clean', {
        method: 'POST', body: { dataset_id: S.dataset.id, config: cfg },
      });
      applyDataset(data, { silent: false });
      renderCleanResult(data);
      $('#cleanJson').value = JSON.stringify(data.cleaning.config || cfg, null, 2);
      toast(`清洗完成：${data.cleaning.stats.rows_before} → ${data.cleaning.stats.rows_after} 行`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function renderCleanResult(data) {
  const cleaning = data && data.cleaning;
  if (!cleaning) {
    $('#cleanStats').innerHTML = `<div><b>—</b><small>清洗前</small></div><div><b>—</b><small>清洗后</small></div><div><b>—</b><small>删除行</small></div><div><b>—</b><small>步骤</small></div>`;
    $('#cleanLog').innerHTML = `<div class="empty">运行清洗后显示每一步处理记录</div>`;
    $('#cleanPreview').innerHTML = `<div class="empty">暂无结果</div>`;
    $('#cleanStatus').textContent = '等待运行';
    return;
  }
  const st = cleaning.stats || {};
  const logs = cleaning.log || [];
  $('#cleanStats').innerHTML = [
    [st.rows_before ?? '—', '清洗前'], [st.rows_after ?? '—', '清洗后'],
    [st.rows_removed ?? 0, '删除行'], [logs.length, '步骤'],
  ].map(([v, k]) => `<div><b>${esc(v)}</b><small>${k}</small></div>`).join('');
  $('#cleanStatus').textContent = `完成 · ${(st.cols_before ?? '—')} → ${(st.cols_after ?? '—')} 列`;
  const rows = logs.map(l => [
    l.step || '', l.detail || '', `${l.rows_before ?? ''} → ${l.rows_after ?? ''}`,
  ]);
  $('#cleanLog').innerHTML = rows.length
    ? `<table class="data-table"><thead><tr><th>步骤</th><th>处理详情</th><th>行数变化</th></tr></thead><tbody>${rows.map((r, i) => `<tr><td class="row-head">${esc(r[0])}</td><td>${esc(r[1])}</td><td class="num">${esc(r[2])}</td></tr>`).join('')}</tbody></table>`
    : `<div class="empty">清洗执行成功，但所有规则均未产生变化</div>`;
  $('#cleanPreview').innerHTML = tableHTML(cleanResultPreview(data), { wrapClass: '', empty: '暂无预览' });
  S.cleaning = cleaning;
}

function cleanResultPreview(data) {
  const rows = (data.preview && data.preview.rows) || [];
  return {
    columns: (data.preview && data.preview.columns) || [],
    rows: rows.slice(0, 30),
    row_count: (data.preview && data.preview.row_count) || rows.length,
  };
}

/* ------------------------------------------------------------ 透视 */
function selectedValues(sel) { return Array.from(sel.selectedOptions).map(o => o.value).filter(Boolean); }

function renderPivotEmpty() {
  $('#pivotMetrics').innerHTML = `<div class="empty">生成后显示关键指标</div>`;
  $('#pivotTable').innerHTML = `<div class="empty">还没有透视结果</div>`;
  $('#pivotChart').innerHTML = `<div class="empty">生成透视后自动出图</div>`;
  $('#pivotShape').textContent = '—';
}

async function runPivot() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  const rows = selectedValues($('#pivotRows'));
  const cols = selectedValues($('#pivotCols'));
  const values = selectedValues($('#pivotValues'));
  if (!values.length) { toast('请至少选择一个值字段', 'error'); return; }
  const grain = $('#pivotGrain').value;
  let dateColumn = null;
  if (grain) {
    const dateCols = S.columns.filter(c => c.kind === 'date').map(c => c.name);
    dateColumn = rows.find(r => dateCols.includes(r)) || (dateCols.length ? dateCols[0] : null);
    if (!dateColumn) toast('数据里没有日期字段，日期粒度不会生效', 'error');
  }
  try {
    await busy('正在生成透视表…', async () => {
      const res = await api('/api/pivot', {
        method: 'POST',
        body: {
          dataset_id: S.dataset.id, rows, cols, values,
          aggfunc: $('#pivotAgg').value,
          margins: $('#pivotMargins').checked,
          date_grain: grain || null, date_column: dateColumn,
          theme: S.theme,
        },
      });
      S.pivot = Object.assign({}, res.pivot, { chart_url: res.chart_url });
      renderPivot(res);
      toast('透视表已生成', 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function renderPivot(res) {
  const p = res.pivot;
  $('#pivotMetrics').innerHTML = metricsHTML(p.metrics || []);
  $('#pivotTable').innerHTML = tableHTML(p.table, { wrapClass: 'tall', rowHead: true, empty: '没有可汇总的数据' });
  $('#pivotShape').textContent = p.table ? `${p.table.rows.length} 行 × ${p.table.columns.length} 列` : '—';
  $('#pivotChart').innerHTML = res.chart_url
    ? `<img src="${esc(res.chart_url)}?t=${Date.now()}" alt="透视图">`
    : `<div class="empty">当前透视没有可绘制的图表</div>`;
}

function addPivotChart() {
  if (!S.pivot || !S.pivot.chart_url) { toast('先生成透视表', 'error'); return; }
  const title = `数据透视：${(S.pivot.rows || []).join(' × ') || '全部'}`;
  addChartToGallery(title, S.pivot.chart_url, 'pivot');
  toast('已加入报告素材库', 'ok');
}

/* ------------------------------------------------------------ 统计 */
async function loadStatsCatalog() {
  try {
    const data = await api('/api/stats/methods');
    S.statsCatalog = data.methods;
    const sel = $('#statsMethod');
    const methods = data.methods.methods || [];
    const groups = data.methods.groups || [];
    sel.innerHTML = groups.map(g => {
      const items = methods.filter(m => m.group === g);
      return items.length ? `<optgroup label="${esc(g)}">${items.map(m => `<option value="${esc(m.id)}">${esc(m.label)}</option>`).join('')}</optgroup>` : '';
    }).join('');
    if (methods.length) {
      S.statsMethod = methods[0].id;
      sel.value = S.statsMethod;
      renderStatsForm();
    }
  } catch (e) {
    toast(`统计方法加载失败：${e.message}`, 'error');
  }
}

function renderStatsForm() {
  const catalog = S.statsCatalog;
  if (!catalog) return;
  const method = (catalog.methods || []).find(m => m.id === $('#statsMethod').value) || (catalog.methods || [])[0];
  if (!method) return;
  S.statsMethod = method.id;
  $('#statsDesc').textContent = method.desc || '';
  const params = method.params || [];
  const profileCols = (S.profile && S.profile.columns) || [];
  const kindOf = name => (S.columns.find(c => c.name === name) || {}).kind || 'text';
  const numeric = S.columns.filter(c => c.kind === 'numeric').map(c => c.name);
  const cats = S.columns.filter(c => c.kind !== 'numeric').map(c => c.name);
  const dates = S.columns.filter(c => c.kind === 'date').map(c => c.name);
  const binary = S.columns.filter(c => {
    const p = profileCols.find(x => x.column === c.name);
    return p && p.unique === 2;
  }).map(c => c.name);

  const defaults = {};
  params.forEach(p => {
    if (p.type === 'columns') {
      const pool = numeric.length ? numeric : S.columns.map(c => c.name);
      defaults[p.key] = pool.slice(0, Math.min(3, pool.length));
    } else if (p.type === 'column') {
      if (p.key === 'date') defaults[p.key] = dates[0] || S.columns[0]?.name || '';
      else if (['group', 'row', 'col'].includes(p.key)) defaults[p.key] = cats[0] || S.columns[0]?.name || '';
      else if (['y', 'event', 'success'].includes(p.key)) defaults[p.key] = binary[0] || numeric[0] || S.columns[0]?.name || '';
      else defaults[p.key] = numeric[0] || S.columns[0]?.name || '';
    } else if (p.type === 'select') {
      defaults[p.key] = p.default ?? (p.options && p.options[0] && p.options[0].value) ?? '';
    } else if (p.type === 'number') {
      defaults[p.key] = p.default ?? 0;
    } else {
      defaults[p.key] = p.default ?? '';
    }
  });
  S.statsDefaults = defaults;

  $('#statsParams').innerHTML = params.map(p => {
    const label = `<label>${esc(p.label || p.key)}${p.required ? ' <span style="color:var(--danger)">*</span>' : ''}${p.hint ? `<span class="hint">${esc(p.hint)}</span>` : ''}</label>`;
    if (p.type === 'columns') {
      const pool = p.key === 'columns' && numeric.length ? numeric : S.columns.map(c => c.name);
      return `<div class="field">${label}<select multiple size="4" data-param="${esc(p.key)}">${pool.map(c => `<option value="${esc(c)}" ${defaults[p.key].includes(c) ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select></div>`;
    }
    if (p.type === 'column') {
      let pool = S.columns.map(c => c.name);
      if (p.key === 'date') pool = dates.length ? dates : pool;
      if (['group', 'row', 'col'].includes(p.key) && cats.length) pool = cats;
      if (['y', 'event', 'success'].includes(p.key) && binary.length) pool = binary;
      return `<div class="field">${label}<select data-param="${esc(p.key)}"><option value="">— 请选择 —</option>${pool.map(c => `<option value="${esc(c)}" ${defaults[p.key] === c ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select></div>`;
    }
    if (p.type === 'select') {
      return `<div class="field">${label}<select data-param="${esc(p.key)}">${(p.options || []).map(o => `<option value="${esc(o.value)}" ${defaults[p.key] === o.value ? 'selected' : ''}>${esc(o.label)}</option>`).join('')}</select></div>`;
    }
    if (p.type === 'number') {
      return `<div class="field">${label}<input type="number" step="any" data-param="${esc(p.key)}" value="${esc(defaults[p.key])}"></div>`;
    }
    return `<div class="field">${label}<input data-param="${esc(p.key)}" value="${esc(defaults[p.key])}"></div>`;
  }).join('');
}

function collectStatsParams() {
  const out = {};
  $$('#statsParams [data-param]').forEach(el => {
    const key = el.dataset.param;
    if (el.multiple) out[key] = selectedValues(el);
    else if (el.type === 'number') out[key] = el.value === '' ? null : Number(el.value);
    else out[key] = el.value;
  });
  return out;
}

async function runStats() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  const method = $('#statsMethod').value;
  const params = collectStatsParams();
  try {
    await busy('正在计算统计结果…', async () => {
      const res = await api('/api/stats', { method: 'POST', body: { dataset_id: S.dataset.id, method, params, theme: S.theme } });
      const item = Object.assign({}, res.result, { chart_url: res.chart_url, at: new Date().toLocaleTimeString() });
      S.statsHistory.unshift(item);
      renderStatsResult(item);
      renderStatsHistory();
      renderExportSummary();
      toast(`${item.label || '分析'}已完成`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function renderStatsResult(res) {
  const box = $('#statsResult');
  if (!res) { box.innerHTML = `<div class="empty big">选择方法并运行，结果、解释与图表会显示在这里</div>`; return; }
  const metrics = res.metrics || [];
  const tables = res.tables || [];
  box.innerHTML = `
    <div class="stats-result-head"><div><h3>${esc(res.label || res.method || '分析结果')}</h3><p>${esc(res.method || '')} · ${new Date().toLocaleString('zh-CN')}</p></div><span class="badge ok"><svg style="width:11px;height:11px"><use href="#i-check"/></svg> 已完成</span></div>
    ${metrics.length ? metricsHTML(metrics) : ''}
    ${res.interpretation ? `<div class="result-section"><h4>结论解读</h4><div class="interpretation">${esc(res.interpretation)}</div></div>` : ''}
    ${tables.map(t => `<div class="result-section"><h4>${esc(t.name || '结果表')}</h4>${tableHTML(t, { wrapClass: 'compact', rowHead: true })}</div>`).join('')}
    ${res.chart_url ? `<div class="result-section"><h4>图表</h4><div class="chart-holder"><img src="${esc(res.chart_url)}?t=${Date.now()}" alt="分析图"></div></div>` : ''}
  `;
}

function renderStatsHistory() {
  const box = $('#statsHistory');
  $('#statsCount').textContent = `${S.statsHistory.length} 项`;
  if (!S.statsHistory.length) {
    box.innerHTML = `<div class="empty">运行后自动加入导出报告</div>`;
    return;
  }
  box.innerHTML = S.statsHistory.map((h, i) => `<div class="history-item" data-history="${i}"><span class="hi-dot"></span><b>${esc(h.label || h.method || '分析')}</b><small>${esc(h.at || '')}</small></div>`).join('');
}

function showStatsHistory(i) {
  const item = S.statsHistory[i];
  if (!item) return;
  S.statsMethod = item.method;
  if ($('#statsMethod').value !== item.method) $('#statsMethod').value = item.method;
  renderStatsForm();
  renderStatsResult(item);
  scrollTop();
  toast('已回看本次分析结果');
}

/* ------------------------------------------------------------ 优化 */
async function loadOptimizeModels() {
  try {
    const data = await api('/api/optimize/models');
    S.optModels = data.models.models || [];
    renderOptModels();
    if (S.optModels.length) selectOptModel(S.optModels[0].id);
  } catch (e) {
    toast(`优化模型加载失败：${e.message}`, 'error');
  }
}

function renderOptModels() {
  $('#optModels').innerHTML = S.optModels.map(m => `<button class="opt-model ${S.optModel && S.optModel.id === m.id ? 'active' : ''}" data-opt="${esc(m.id)}"><b>${esc(m.label)}</b><small>${esc(m.type)}</small></button>`).join('');
}

function selectOptModel(id) {
  const m = S.optModels.find(x => x.id === id);
  if (!m) return;
  S.optModel = m;
  const param = (m.params || [])[0] || {};
  const def = param.default ?? {};
  $('#optTitle').textContent = m.label || '优化模型';
  $('#optType').textContent = m.type || '';
  $('#optDesc').textContent = m.desc || '';
  $('#optJson').value = JSON.stringify(def, null, 2);
  $('#optStatus').textContent = '等待求解';
  S.optimizeResult = null;
  emptyInto('#optResult', '点击「求解」查看最优方案与模拟结果');
  renderOptModels();
}

async function runOptimize() {
  if (!S.optModel) { toast('请选择优化模型', 'error'); return; }
  let payload;
  try {
    payload = JSON.parse($('#optJson').value);
    if (!payload || typeof payload !== 'object' || Array.isArray(payload)) throw new Error('参数必须是 JSON 对象');
  } catch (e) { toast(`参数 JSON 错误：${e.message}`, 'error'); return; }
  try {
    await busy('正在求解，复杂模型可能需要几秒…', async () => {
      const res = await api('/api/optimize', { method: 'POST', body: { model: S.optModel.id, params: { data: payload }, theme: S.theme } });
      const item = Object.assign({}, res.result, { chart_url: res.chart_url, at: new Date().toLocaleTimeString() });
      S.optimizeResult = item;
      renderOptimizeResult(item);
      renderExportSummary();
      $('#optStatus').textContent = `已求解 · ${new Date().toLocaleTimeString()}`;
      toast('求解完成', 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function renderOptimizeResult(res) {
  const box = $('#optResult');
  if (!res) { box.innerHTML = `<div class="card"><div class="empty big">选择模型并求解</div></div>`; return; }
  const metrics = res.metrics || [];
  const tables = res.tables || [];
  box.innerHTML = `
    <div class="card">
      <div class="stats-result-head"><div><h3>${esc(res.label || '优化结果')}</h3><p>${esc(res.type || '')} · ${new Date().toLocaleString('zh-CN')}</p></div><span class="badge ok">最优解</span></div>
      ${metrics.length ? metricsHTML(metrics) : ''}
      ${res.interpretation ? `<div class="result-section"><h4>结果解读</h4><div class="interpretation">${esc(res.interpretation)}</div></div>` : ''}
    </div>
    ${tables.map(t => `<div class="card"><div class="card-head"><h3>${esc(t.name || '结果表')}</h3></div>${tableHTML(t, { wrapClass: 'compact', rowHead: true })}</div>`).join('')}
    ${res.chart_url ? `<div class="card"><div class="card-head"><h3>结果图</h3></div><div class="chart-holder"><img src="${esc(res.chart_url)}?t=${Date.now()}" alt="优化结果图"></div></div>` : ''}
  `;
}

/* ------------------------------------------------------------ 图表 */
function renderChartSuggestions() {
  const box = $('#chartSuggest');
  if (!S.chartSuggestions.length) { box.innerHTML = `<div class="empty">导入数据后显示建议</div>`; return; }
  box.innerHTML = S.chartSuggestions.map((s, i) => `<button class="suggest-card" data-suggest="${i}"><span class="sg-icon"><svg style="width:14px;height:14px"><use href="#i-chart"/></svg></span><span><b>${esc(s.title || s.type)}</b><small>${esc(s.why || s.type)}</small></span></button>`).join('');
}

function fillChartFromSpec(s) {
  $('#chartKind').value = s.type || 'bar';
  const x = s.x || '';
  const y = s.y || '';
  if (x) { $('#chartX').value = x; }
  if (y) { Array.from($('#chartY').options).forEach(o => { o.selected = o.value === y; }); }
  $('#chartTitle').value = s.title || '';
}

async function runChart() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  const kind = $('#chartKind').value;
  const x = $('#chartX').value;
  const y = selectedValues($('#chartY'));
  const group = $('#chartGroup').value;
  if (['bar', 'line', 'area', 'pie', 'donut', 'pareto', 'scatter', 'box'].includes(kind) && !y.length) {
    toast('请至少选择一个 Y 字段', 'error'); return;
  }
  if (['bar', 'line', 'area', 'pie', 'donut', 'pareto', 'histogram'].includes(kind) && !x) {
    toast('请选择一个 X 字段', 'error'); return;
  }
  try {
    await busy('正在绘制图表…', async () => {
      const res = await api('/api/chart/build', {
        method: 'POST',
        body: {
          dataset_id: S.dataset.id, kind, x, y, group: group || null,
          agg: $('#chartAgg').value, title: $('#chartTitle').value.trim(),
          theme: $('#chartTheme').value || S.theme,
        },
      });
      $('#chartPreview').innerHTML = res.chart_url
        ? `<img src="${esc(res.chart_url)}?t=${Date.now()}" alt="图表">`
        : `<div class="empty">没有生成图表</div>`;
      $('#chartHint').textContent = `${kind} · ${new Date().toLocaleTimeString()}`;
      addChartToGallery($('#chartTitle').value.trim() || suggestTitle(kind, x, y), res.chart_url, kind);
      S.lastChartSpec = res.spec;
      toast('图表已生成并加入素材库', 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function suggestTitle(kind, x, y) {
  const label = ({ bar: '柱状图', line: '趋势图', area: '面积图', histogram: '分布', scatter: '散点图', box: '箱线图', pie: '占比', donut: '占比', heatmap: '相关性', pareto: '帕累托' })[kind] || '图表';
  return `${y && y.length ? y[0] : ''}${x ? ` 按 ${x}` : ''} · ${label}`.trim();
}

function addChartToGallery(title, url, type) {
  if (!url) return;
  if (S.charts.some(c => c.url === url)) return;
  S.charts.unshift({ title: title || '图表', url, type: type || 'chart' });
  renderChartGallery();
  renderExportSummary();
}

function renderChartGallery() {
  const box = $('#chartGallery');
  $('#chartCount').textContent = `${S.charts.length} 张`;
  if (!S.charts.length) { box.innerHTML = `<div class="empty">生成的图表会出现在这里</div>`; return; }
  box.innerHTML = S.charts.map((c, i) => `<div class="gallery-item" data-gallery="${i}" title="点击查看原图"><img src="${esc(c.url)}?t=${Date.now()}" alt="${esc(c.title)}"><div class="gi-meta"><b>${esc(c.title)}</b><small>${esc(c.type || '')}</small></div></div>`).join('');
}

/* ------------------------------------------------------------ 多表模型 */
function renderModelTables() {
  const box = $('#modelTables');
  if (!S.model.tables.length) { box.innerHTML = `<div class="empty">还没有加入表</div>`; return; }
  box.innerHTML = S.model.tables.map((t, i) => `<div class="model-table-row"><span class="mt-icon">${esc((t.name || 'T').slice(0, 2))}</span><div class="mt-copy"><b>${esc(t.name)}</b><small>${t.rows} 行 · ${t.columns.length} 列</small></div><button class="icon-btn" data-remove-table="${i}" title="移除">×</button></div>`).join('');
}

function newRelation() {
  const a = S.model.tables[0], b = S.model.tables[1];
  if (!a || !b) return null;
  return { left_table: a.name, left_col: a.columns[0] || '', right_table: b.name, right_col: b.columns[0] || '', how: 'left' };
}

function renderRelations() {
  const box = $('#relList');
  if (S.model.tables.length < 2) { box.innerHTML = `<div class="empty">先加入至少两张表，再添加关系</div>`; return; }
  if (!S.model.relationships.length) { box.innerHTML = `<div class="empty">还没有关系，点击右上角「添加关系」</div>`; return; }
  box.innerHTML = S.model.relationships.map((r, i) => {
    const lt = S.model.tables.find(t => t.name === r.left_table);
    const rt = S.model.tables.find(t => t.name === r.right_table);
    const leftCols = lt ? lt.columns : [];
    const rightCols = rt ? rt.columns : [];
    return `<div class="rel-row" data-rel="${i}">
      <div class="rel-side">
        <select data-rel-field="left_table">${S.model.tables.map(t => `<option ${t.name === r.left_table ? 'selected' : ''}>${esc(t.name)}</option>`).join('')}</select>
        <select data-rel-field="left_col">${leftCols.map(c => `<option ${c === r.left_col ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
      </div>
      <span class="rel-arrow">→</span>
      <div class="rel-side">
        <select data-rel-field="right_table">${S.model.tables.map(t => `<option ${t.name === r.right_table ? 'selected' : ''}>${esc(t.name)}</option>`).join('')}</select>
        <select data-rel-field="right_col">${rightCols.map(c => `<option ${c === r.right_col ? 'selected' : ''}>${esc(c)}</option>`).join('')}</select>
      </div>
      <button class="icon-btn" data-remove-rel="${i}" title="删除关系">×</button>
    </div>`;
  }).join('');
}

async function uploadModelTables(files) {
  if (!files || !files.length) return;
  const form = new FormData();
  Array.from(files).forEach(f => form.append('files', f));
  try {
    await busy('正在读取模型表…', async () => {
      const res = await api('/api/model/upload', { method: 'POST', form: true, body: form });
      (res.tables || []).forEach(t => {
        let name = t.name, n = 2;
        while (S.model.tables.some(x => x.name === name)) name = `${t.name}_${n++}`;
        S.model.tables.push({ id: t.id, name, rows: t.rows, columns: t.columns });
      });
      if (!S.model.relationships.length && S.model.tables.length >= 2) {
        const rel = newRelation();
        if (rel) S.model.relationships.push(rel);
      }
      renderModelTables();
      renderRelations();
      toast(`已加入 ${res.tables.length} 张表`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

async function joinModel() {
  if (!S.dataset && !S.model.tables.length) { toast('请先加入数据表', 'error'); return; }
  if (S.model.tables.length < 2) { toast('至少需要两张表', 'error'); return; }
  if (!S.model.relationships.length) { toast('请至少添加一条关系', 'error'); return; }
  try {
    await busy('正在连接多表并建立 SQLite…', async () => {
      const res = await api('/api/model/join', {
        method: 'POST',
        body: {
          tables: S.model.tables.map(t => ({ id: t.id, name: t.name })),
          relationships: S.model.relationships,
          base: S.model.relationships[0]?.left_table || S.model.tables[0].name,
          name: '多表连接结果',
        },
      });
      applyDataset(res);
      S.modelInfo = res.model;
      S.sqlite = res.model.sqlite;
      const schema = res.model.schema_live || res.model.schema || [];
      $('#sqlPath').value = res.model.sqlite;
      const preferred = S.modelInfo.tables[0]?.name;
      const first = schema.find(s => s.table === preferred)?.table || schema[0]?.table;
      $('#sqlInput').value = first ? `SELECT * FROM ${first} LIMIT 100` : 'SELECT * FROM sales LIMIT 100';
      renderModelSummary(res.model, schema);
      renderModelTables();
      renderRelations();
      goPage('model');
      toast('多表模型已建立，可继续 SQL 查询或分析', 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function renderModelSummary(model, schema) {
  const box = $('#modelSummary');
  if (!model) {
    $('#modelStatus').textContent = '等待建立';
    box.innerHTML = `<div class="empty">建立后显示连接日志、匹配率与数据库结构</div>`;
    return;
  }
  $('#modelStatus').textContent = `已建立 · ${(model.tables || []).length} 表`;
  const logs = model.join_logs || [];
  const logRows = logs.map(l => [l.left_table, l.right_table, `${l.rows_before}`, `${l.rows_after}`, `${l.matched_keys}/${l.right_rows}`]);
  const logHTML = logRows.length
    ? `<table class="data-table"><thead><tr><th>左表</th><th>右表</th><th>连接前</th><th>连接后</th><th>匹配键</th></tr></thead><tbody>${logRows.map(r => `<tr>${r.map((v, i) => `<td class="${i > 1 ? 'num' : ''}">${esc(v)}</td>`).join('')}</tr>`).join('')}</tbody></table>`
    : `<div class="empty">未配置关系，使用单表</div>`;
  const schemaList = Array.isArray(schema) ? schema : (Array.isArray(schema?.tables) ? schema.tables : []);
  const schemaHTML = schemaList.map(t => `<div class="model-kv"><span>${esc(t.table || t.name)}</span><span>${t.rows} 行 · ${(t.columns || []).length} 列</span></div>`).join('') || '<div class="hint">无数据库结构</div>';
  const rels = (model.relationships || []).map(r => `<div class="model-kv"><span>${esc(r.left_table)}.${esc(r.left_col)} → ${esc(r.right_table)}.${esc(r.right_col)}</span><span>${esc(r.how || 'left')}</span></div>`).join('');
  box.innerHTML = `
    <div class="model-summary-box">
      <div class="model-kv"><span>SQLite 数据库</span><span>${esc((model.sqlite || '').split(/[\\/]/).pop() || '—')}</span></div>
      <h4>连接日志</h4>${logHTML}
      ${rels ? `<h4>关系</h4>${rels}` : ''}
      <h4>数据库结构</h4>${schemaHTML}
    </div>`;
}

async function runSql() {
  const path = $('#sqlPath').value.trim();
  const sql = $('#sqlInput').value.trim();
  if (!path) { toast('请先建立模型，填入数据库路径', 'error'); return; }
  if (!sql) { toast('请输入 SQL', 'error'); return; }
  try {
    await busy('正在执行只读查询…', async () => {
      const res = await api('/api/model/sql', { method: 'POST', body: { path, sql, limit: 1000 } });
      S.sqlResult = { query: sql, table: res.result.table };
      $('#sqlResult').innerHTML = tableHTML(res.result.table, { wrapClass: 'compact', empty: '查询没有返回记录' });
      toast(`查询完成，返回 ${res.result.returned} 行`, 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

/* ------------------------------------------------------------ 导出 */
function renderExportSummary() {
  const items = [
    ['数据集', !!S.dataset], ['清洗记录', !!S.cleaning], ['数据透视', !!S.pivot],
    ['统计分析', S.statsHistory.length], ['优化模拟', !!S.optimizeResult],
    ['图表', S.charts.length], ['多表模型', !!S.modelInfo],
  ];
  $('#exportSummary').innerHTML = items.map(([name, has]) => {
    const label = typeof has === 'number' ? `${name} ${has}` : name;
    return `<span class="export-pill ${has ? 'has' : ''}"><span class="dot"></span>${esc(label)}</span>`;
  }).join('');
  if (S.dataset) {
    $('#exportTitle').value = $('#exportTitle').value || `${S.dataset.name || '数据'}分析报告`;
  }
}

async function runExport() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  const notes = $('#exportNotes').value.split('\n').map(s => s.trim()).filter(Boolean);
  try {
    await busy('正在组装 Excel 报告，可能需要几秒…', async () => {
      const res = await api('/api/export', {
        method: 'POST',
        body: {
          dataset_id: S.dataset.id,
          title: $('#exportTitle').value.trim() || '数据分析报告',
          notes,
          profile: S.profile,
          cleaning: S.cleaning ? { config: S.cleaning.config, log: S.cleaning.log, stats: S.cleaning.stats } : null,
          pivot: S.pivot,
          stats_results: S.statsHistory,
          optimize: S.optimizeResult ? [S.optimizeResult] : [],
          charts: S.charts,
          model: S.modelInfo,
          sql: S.sqlResult,
          theme: S.theme,
        },
      });
      $('#exportStatus').textContent = `已生成 · ${new Date().toLocaleTimeString()}`;
      $('#exportResult').innerHTML = `<div class="download-box"><div class="download-icon"><svg><use href="#i-download"/></svg></div><div><b>${esc(res.filename)}</b><small>${(res.size / 1024).toFixed(0)} KB · Excel 多 Sheet 报告</small></div><a class="btn primary sm" href="${esc(res.download_url)}" target="_blank">下载报告</a></div>`;
      toast('Excel 报告已生成', 'ok');
    });
  } catch (e) { toast(e.message, 'error'); }
}

function downloadCsv() {
  if (!S.dataset) { toast('请先导入数据', 'error'); return; }
  window.location.href = `/api/dataset/${encodeURIComponent(S.dataset.id)}/csv`;
}

/* ------------------------------------------------------------ 主题 */
async function applyTheme(name) {
  S.theme = name || 'ocean';
  localStorage.setItem('df.theme', S.theme);
  $$('.theme-dot').forEach(d => d.classList.toggle('active', d.dataset.theme === S.theme));
  try {
    const res = await fetch(`/static/themes/${encodeURIComponent(S.theme)}.json`, { cache: 'no-store' });
    if (!res.ok) throw new Error('theme');
    const t = await res.json();
    const root = document.documentElement.style;
    root.setProperty('--bg', t.bg || '#f4f6fa');
    root.setProperty('--panel', '#ffffff');
    root.setProperty('--text', t.text || '#101828');
    root.setProperty('--muted', t.muted || '#667085');
    root.setProperty('--grid', t.grid || '#e4e8ef');
    root.setProperty('--accent', t.accent || '#2563eb');
    root.setProperty('--accent2', t.accent2 || '#0ea5e9');
    root.setProperty('--accent-soft', hexA(t.accent || '#2563eb', .08));
    root.setProperty('--accent-line', hexA(t.accent || '#2563eb', .22));
    root.setProperty('--accent-ink', '#ffffff');
    const sel = $('#chartTheme');
    if (sel) {
      const current = sel.value || S.theme;
      sel.innerHTML = S.themes.map(x => `<option value="${esc(x.file)}">${esc(x.name)}</option>`).join('');
      sel.value = S.themes.some(x => x.file === current) ? current : S.theme;
    }
  } catch (_) { /* 保持默认 */ }
}

function hexA(hex, alpha) {
  const h = String(hex).replace('#', '');
  const full = h.length === 3 ? h.split('').map(c => c + c).join('') : h;
  const n = parseInt(full, 16);
  return `rgba(${(n >> 16) & 255}, ${(n >> 8) & 255}, ${n & 255}, ${alpha})`;
}

function initThemes() {
  S.themes = $$('.theme-dot').map(d => ({ file: d.dataset.theme, name: d.title || d.dataset.theme }));
  const sel = $('#chartTheme');
  sel.innerHTML = S.themes.map(x => `<option value="${esc(x.file)}">${esc(x.name)}</option>`).join('');
  const saved = localStorage.getItem('df.theme') || 'ocean';
  applyTheme(saved);
}

/* ------------------------------------------------------------ 事件绑定 */
function bindEvents() {
  $$('.nav-item').forEach(btn => btn.addEventListener('click', () => goPage(btn.dataset.page)));
  $$('[data-goto]').forEach(btn => btn.addEventListener('click', () => goPage(btn.dataset.goto)));

  $('#uploadBtn').addEventListener('click', e => { e.stopPropagation(); $('#fileInput').click(); });
  $('#folderBtn').addEventListener('click', e => { e.stopPropagation(); $('#folderInput').click(); });
  $('#dropzone').addEventListener('click', e => {
    if (e.target.closest('button')) return;
    $('#fileInput').click();
  });
  $('#fileInput').addEventListener('change', e => {
    const f = e.target.files[0];
    if (f && isDocFile(f)) uploadDocs([f]); else uploadFile(f);
    e.target.value = '';
  });
  $('#folderInput').addEventListener('change', e => { importFolderFiles(e.target.files); e.target.value = ''; });
  ['dragover', 'dragenter'].forEach(ev => $('#dropzone').addEventListener(ev, e => { e.preventDefault(); $('#dropzone').classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach(ev => $('#dropzone').addEventListener(ev, e => { e.preventDefault(); $('#dropzone').classList.remove('dragover'); }));
  $('#dropzone').addEventListener('drop', e => { handleImportDrop(e); });
  $$('.sample-item').forEach(btn => btn.addEventListener('click', () => {
    if (btn.dataset.pack) loadSamplePack(btn.dataset.pack);
    else loadSample(btn.dataset.file);
  }));

  $('#excelBtn')?.addEventListener('click', openExcelTemplate);
  $('#pathBtn').addEventListener('click', openPathModal);
  $('#pathClose').addEventListener('click', () => $('#pathModal').classList.add('hidden'));
  $('#pathBrowse').addEventListener('click', browseWorkPath);
  $('#pathSave').addEventListener('click', saveWorkPath);
  $('#pathScan').addEventListener('click', scanWorkPath);
  $('#pathModal').addEventListener('click', e => { if (e.target.id === 'pathModal') e.target.classList.add('hidden'); });

  $('#docUploadBtn').addEventListener('click', e => { e.stopPropagation(); $('#docInput').click(); });
  $('#docDrop').addEventListener('click', e => { if (!e.target.closest('button')) $('#docInput').click(); });
  $('#docInput').addEventListener('change', e => { uploadDocs(e.target.files); e.target.value = ''; });
  ['dragover', 'dragenter'].forEach(ev => $('#docDrop').addEventListener(ev, e => { e.preventDefault(); $('#docDrop').classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach(ev => $('#docDrop').addEventListener(ev, e => { e.preventDefault(); $('#docDrop').classList.remove('dragover'); }));
  $('#docDrop').addEventListener('drop', e => { if (e.dataTransfer.files.length) uploadDocs(e.dataTransfer.files); });
  $('#docAskBtn').addEventListener('click', askDoc);
  $('#docQuestion').addEventListener('keydown', e => {
    if ((e.ctrlKey || e.metaKey) && e.key === 'Enter') askDoc();
  });

  $('#cleanAutoBtn').addEventListener('click', autoClean);
  $('#cleanRunBtn').addEventListener('click', runClean);
  $('#cleanTypeChips').addEventListener('click', e => {
    const chip = e.target.closest('.chip');
    if (!chip) return;
    chip.classList.toggle('selected');
    const col = chip.dataset.col;
    const on = chip.classList.contains('selected');
    if (on) S.cleanTypeMap[col] = chip.dataset.kind || 'numeric';
    else delete S.cleanTypeMap[col];
    const label = chip.querySelector('b');
    if (label) label.textContent = on ? (chip.dataset.kind === 'datetime' ? '日期' : '数值') : '转数值';
  });
  $('#cleanJsonApply').addEventListener('click', () => {
    try {
      const cfg = JSON.parse($('#cleanJson').value || '{}');
      setCleanSwitches(cfg);
      S.cleanTypeMap = Object.assign({}, cfg.type_convert || {});
      renderCleanTypes();
      toast('已从 JSON 同步基础规则', 'ok');
    } catch (e) { toast(`JSON 解析失败：${e.message}`, 'error'); }
  });

  $('#pivotRun').addEventListener('click', runPivot);
  $('#pivotAdd').addEventListener('click', addPivotChart);
  $('#pivotGrain').addEventListener('change', () => {
    if ($('#pivotGrain').value && !$('#pivotRows').selectedOptions.length) toast('请先在行维度选择一个日期字段');
  });

  $('#statsMethod').addEventListener('change', renderStatsForm);
  $('#statsRun').addEventListener('click', runStats);
  $('#statsHistory').addEventListener('click', e => {
    const item = e.target.closest('[data-history]');
    if (item) showStatsHistory(Number(item.dataset.history));
  });

  $('#optModels').addEventListener('click', e => {
    const btn = e.target.closest('[data-opt]');
    if (btn) selectOptModel(btn.dataset.opt);
  });
  $('#optRun').addEventListener('click', runOptimize);
  $('#optReset').addEventListener('click', () => {
    if (S.optModel) {
      const def = (S.optModel.params || [])[0]?.default ?? {};
      $('#optJson').value = JSON.stringify(def, null, 2);
      toast('已恢复默认参数');
    }
  });

  $('#chartRun').addEventListener('click', runChart);
  $('#chartSuggest').addEventListener('click', e => {
    const btn = e.target.closest('[data-suggest]');
    if (!btn) return;
    const s = S.chartSuggestions[Number(btn.dataset.suggest)];
    if (s) fillChartFromSpec(s);
  });
  $('#chartGallery').addEventListener('click', e => {
    const item = e.target.closest('[data-gallery]');
    if (!item) return;
    const c = S.charts[Number(item.dataset.gallery)];
    if (c) window.open(c.url, '_blank', 'noopener');
  });

  $('#modelUploadBtn').addEventListener('click', e => { e.stopPropagation(); $('#modelFile').click(); });
  $('#modelDrop').addEventListener('click', () => $('#modelFile').click());
  $('#modelFile').addEventListener('change', e => { uploadModelTables(e.target.files); e.target.value = ''; });
  ['dragover', 'dragenter'].forEach(ev => $('#modelDrop').addEventListener(ev, e => { e.preventDefault(); $('#modelDrop').classList.add('dragover'); }));
  ['dragleave', 'drop'].forEach(ev => $('#modelDrop').addEventListener(ev, e => { e.preventDefault(); $('#modelDrop').classList.remove('dragover'); }));
  $('#modelDrop').addEventListener('drop', e => { if (e.dataTransfer.files.length) uploadModelTables(e.dataTransfer.files); });
  $('#modelTables').addEventListener('click', e => {
    const btn = e.target.closest('[data-remove-table]');
    if (!btn) return;
    const i = Number(btn.dataset.removeTable);
    const removed = S.model.tables[i];
    S.model.tables.splice(i, 1);
    S.model.relationships = S.model.relationships.filter(r => r.left_table !== removed.name && r.right_table !== removed.name);
    renderModelTables();
    renderRelations();
  });
  $('#relAdd').addEventListener('click', () => {
    const rel = newRelation();
    if (!rel) { toast('至少需要两张表', 'error'); return; }
    S.model.relationships.push(rel);
    renderRelations();
  });
  $('#relList').addEventListener('change', e => {
    const select = e.target.closest('[data-rel-field]');
    if (!select) return;
    const row = select.closest('[data-rel]');
    const i = Number(row.dataset.rel);
    const rel = S.model.relationships[i];
    if (!rel) return;
    const field = select.dataset.relField;
    rel[field] = select.value;
    if (field === 'left_table') {
      const t = S.model.tables.find(x => x.name === select.value);
      rel.left_col = t ? t.columns[0] || '' : '';
    }
    if (field === 'right_table') {
      const t = S.model.tables.find(x => x.name === select.value);
      rel.right_col = t ? t.columns[0] || '' : '';
    }
    renderRelations();
  });
  $('#relList').addEventListener('click', e => {
    const btn = e.target.closest('[data-remove-rel]');
    if (!btn) return;
    S.model.relationships.splice(Number(btn.dataset.removeRel), 1);
    renderRelations();
  });
  $('#modelJoinBtn').addEventListener('click', joinModel);
  $('#modelAutoBtn').addEventListener('click', autoModelFromFolder);
  $('#sqlRun').addEventListener('click', runSql);
  $('#useJoinedBtn').addEventListener('click', () => {
    if (!S.modelInfo || S.modelInfo.joined_dataset_id !== S.dataset?.id) { toast('请先建立多表模型', 'error'); return; }
    goPage('stats');
    toast('连接结果已作为当前数据集');
  });

  $('#exportRun').addEventListener('click', runExport);
  $('#downloadCsv').addEventListener('click', downloadCsv);
  $('#quickExport').addEventListener('click', () => goPage('export'));
  $('#resetBtn').addEventListener('click', () => {
    if (!confirm('清空当前工作区并回到导入页？服务端保存的历史数据集不会被删除。')) return;
    ['df.dataset', 'df.page'].forEach(k => localStorage.removeItem(k));
    location.href = '/';
  });

  $('#themeSwitch').addEventListener('click', e => {
    const dot = e.target.closest('.theme-dot');
    if (dot) applyTheme(dot.dataset.theme);
  });

  $('#helpBtn').addEventListener('click', () => $('#helpModal').classList.remove('hidden'));
  $('#helpClose').addEventListener('click', () => $('#helpModal').classList.add('hidden'));
  $('#helpModal').addEventListener('click', e => { if (e.target.id === 'helpModal') $('#helpModal').classList.add('hidden'); });
  document.addEventListener('keydown', e => { if (e.key === 'Escape') $('#helpModal').classList.add('hidden'); });
}

/* ------------------------------------------------------------ 启动 */
async function init() {
  bindEvents();
  initThemes();
  await Promise.all([loadStatsCatalog(), loadOptimizeModels(), loadSettings(), loadDesktop()]);
  loadDocs();

  const savedId = localStorage.getItem('df.dataset');
  if (savedId) {
    try {
      const data = await api(`/api/dataset/${encodeURIComponent(savedId)}`);
      applyDataset(data, { silent: true });
    } catch (_) {
      localStorage.removeItem('df.dataset');
    }
  }

  const savedPage = localStorage.getItem('df.page');
  if (savedPage && PAGE_META[savedPage]) goPage(savedPage, { noScroll: true });
  else goPage('import', { noScroll: true });

  if (S.dataset) $('#importSummary').classList.remove('hidden');
  renderChartSuggestions();
  renderModelTables();
  renderRelations();
  renderExportSummary();

  // 健康检查：只用于在控制台留下本地引擎版本，不打扰界面
  api('/api/health').then(d => console.info(`[DataForge] engine ready · python ${d.python} · pandas ${d.pandas}`)).catch(() => {});
}

window.DF = { S, api, toast, applyDataset, goPage };

document.addEventListener('DOMContentLoaded', init);
