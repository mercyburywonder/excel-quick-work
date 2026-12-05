/* DataForge P0 · 连接器 / 字段契约 / 质量规则 / 定时任务 */
(function () {
  'use strict';
  const { S, api, toast, applyDataset } = window.DF || {};
  const $ = (sel, root = document) => root.querySelector(sel);
  const $$ = (sel, root = document) => Array.from(root.querySelectorAll(sel));

  const st = {
    ready: false,
    catalog: null,
    connections: [],
    mappings: [],
    qualities: [],
    jobs: [],
    runs: [],
    datasets: [],
    reports: [],
    mapColumns: [],
    qColumns: [],
    mapRules: [],
    qualityRules: [],
    editConn: null,
    busy: false,
  };

  function esc(value) {
    return String(value == null ? '' : value).replace(/[&<>"']/g, ch => ({
      '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;',
    }[ch]));
  }

  function num(value, fallback = 0) {
    const n = Number(value);
    return Number.isFinite(n) ? n : fallback;
  }

  function badge(text, cls = '') {
    return `<span class="p0-badge ${cls}">${esc(text)}</span>`;
  }

  function empty(el, text) {
    if (el) el.innerHTML = `<div class="empty">${esc(text)}</div>`;
  }

  function setBusy(on, el, text = '处理中…') {
    st.busy = on;
    if (!el) return;
    el.disabled = on;
    if (on) el.dataset.oldText = el.textContent;
    el.textContent = on ? text : (el.dataset.oldText || el.textContent);
  }

  function selected(id) { return $('#' + id)?.value || ''; }

  function columnNames() {
    return (S.columns || []).map(col => typeof col === 'string' ? col : (col.name || col.column || '')).filter(Boolean);
  }

  function table(headers, rows, cls = '') {
    if (!rows.length) return '<div class="empty">暂无数据</div>';
    return `<div class="table-wrap ${cls}"><table><thead><tr>${headers.map(h => `<th>${esc(h)}</th>`).join('')}</tr></thead><tbody>${rows.join('')}</tbody></table></div>`;
  }

  function options(items, valueKey, labelKey, current = '', placeholder = '') {
    const list = (items || []).map(item => {
      const value = typeof item === 'string' ? item : item[valueKey];
      const label = typeof item === 'string' ? item : (item[labelKey] || value);
      return `<option value="${esc(value)}"${String(value) === String(current) ? ' selected' : ''}>${esc(label)}</option>`;
    });
    return (placeholder ? `<option value="">${esc(placeholder)}</option>` : '') + list.join('');
  }

  function fillSelect(sel, items, valueKey, labelKey, current = '', placeholder = '') {
    const el = typeof sel === 'string' ? $('#' + sel) : sel;
    if (el) el.innerHTML = options(items, valueKey, labelKey, current, placeholder);
  }

  function datasetOptions(current = '') {
    return options(st.datasets, 'id', 'name', current, '选择数据集');
  }

  function artifactName(item) {
    return item?.name || item?.dataset_name || item?.id || '未命名';
  }

  function aiNotice() {
    return '本地模式：规则与数据均在当前机器执行。';
  }

  /* ---------------------------------------------------------- data */
  async function refresh() {
    try {
      const [catalog, conn, maps, quals, jobs, runs, ds, reportCatalog] = await Promise.all([
        api('/api/p0/catalog'),
        api('/api/connections'),
        api('/api/mappings'),
        api('/api/qualities'),
        api('/api/jobs'),
        api('/api/job/runs?limit=50'),
        api('/api/datasets'),
        api('/api/report/templates'),
      ]);
      st.catalog = catalog;
      st.connections = conn.connections || [];
      st.mappings = maps.mappings || [];
      st.qualities = quals.qualities || [];
      st.jobs = jobs.jobs || [];
      st.runs = runs.runs || [];
      st.datasets = ds.datasets || [];
      st.reports = reportCatalog.templates || [];
      renderConnections();
      renderMappingSelects();
      renderQualitySelects();
      renderJobs();
      renderRuns();
      renderReports();
      renderCounts();
      if (!st.mapRules.length) applyMappingRules(defaultMappingRules());
      if (!st.qualityRules.length) renderQualityRules();
      bindConnTypes();
    } catch (exc) {
      console.error('P0 refresh failed', exc);
      toast(`P0 加载失败：${exc.message}`, 'error');
    }
  }

  function renderCounts() {
    if ($('#p0CountConn')) $('#p0CountConn').textContent = st.connections.length;
    if ($('#p0CountMap')) $('#p0CountMap').textContent = st.mappings.length;
    if ($('#p0CountQuality')) $('#p0CountQuality').textContent = st.qualities.length;
    if ($('#p0CountJobs')) $('#p0CountJobs').textContent = st.jobs.length;
    if ($('#p0ConnCount')) $('#p0ConnCount').textContent = `${st.connections.length} 个`;
    if ($('#p0JobCount')) $('#p0JobCount').textContent = `${st.jobs.length} 个`;
  }

  /* ---------------------------------------------------------- connections */
  function connectionMeta(type) {
    return (st.catalog?.connections || []).find(x => x.id === type) || null;
  }

  function connSummary(item) {
    const c = item.config || {};
    if (c.path) return c.path;
    if (c.url) return c.url;
    if (c.query) return c.query;
    if (c.connection_string) return 'ODBC 连接串';
    return '未配置';
  }

  function connTypeLabel(type) {
    return connectionMeta(type)?.label || type;
  }

  function renderConnections() {
    const el = $('#p0ConnList');
    if (!el) return;
    if (!st.connections.length) return empty(el, '还没有连接。右侧保存一个 CSV、SQLite 或 API 连接。');
    el.innerHTML = st.connections.map(item => `
      <div class="p0-item" data-cid="${esc(item.id)}">
        <div class="p0-item-main">
          <div class="p0-item-title"><b>${esc(item.name)}</b>${badge(connTypeLabel(item.type), 'info')}</div>
          <small title="${esc(connSummary(item))}">${esc(connSummary(item))}</small>
        </div>
        <div class="p0-item-actions">
          <button class="icon-btn" data-cact="edit" title="编辑">编辑</button>
          <button class="icon-btn" data-cact="run" title="读取为数据集">读取</button>
          <button class="icon-btn danger" data-cact="del" title="删除">删除</button>
        </div>
      </div>`).join('');
  }

  function renderConnFields(values = {}) {
    const type = selected('p0ConnType');
    const meta = connectionMeta(type);
    const el = $('#p0ConnFields');
    if (!el || !meta) return;
    el.innerHTML = (meta.fields || []).map(field => {
      const value = values[field.key] ?? field.default ?? '';
      let input = '';
      if (field.type === 'textarea') {
        input = `<textarea data-cf="${esc(field.key)}" rows="3" placeholder="${esc(field.label)}">${esc(value)}</textarea>`;
      } else if (field.type === 'select') {
        input = `<select data-cf="${esc(field.key)}">${options(field.options || [], 'value', 'label', value, '')}</select>`;
      } else if (field.type === 'number') {
        input = `<input data-cf="${esc(field.key)}" type="number" value="${esc(value)}" placeholder="${esc(field.label)}">`;
      } else {
        input = `<input data-cf="${esc(field.key)}" value="${esc(value)}" placeholder="${esc(field.label)}">`;
      }
      return `<div class="field${field.type === 'textarea' ? ' wide' : ''}">
        <label>${esc(field.label)}${field.required ? ' *' : ''}</label>
        ${input}
      </div>`;
    }).join('');
  }

  function bindConnTypes() {
    const sel = $('#p0ConnType');
    if (!sel) return;
    fillSelect(sel, st.catalog?.connections || [], 'id', 'label', sel.value || 'csv');
    if (!sel.dataset.bound) {
      sel.dataset.bound = '1';
      sel.addEventListener('change', () => { st.editConn = null; renderConnFields(); });
    }
    if (!sel.value) sel.value = 'csv';
    if (!$('#p0ConnFields')?.children.length) renderConnFields();
  }

  function readConnForm() {
    const type = selected('p0ConnType');
    const meta = connectionMeta(type);
    const config = {};
    (meta?.fields || []).forEach(field => {
      const input = $(`[data-cf="${field.key}"]`, $('#p0ConnFields'));
      if (!input) return;
      let value = input.value;
      if (field.type === 'number') value = num(value, field.default || 0);
      config[field.key] = value;
    });
    return {
      id: st.editConn?.id,
      name: ($('#p0ConnName')?.value || '').trim(),
      type,
      config,
    };
  }

  function fillConnForm(item) {
    st.editConn = item || null;
    $('#p0ConnName').value = item?.name || '';
    $('#p0ConnType').value = item?.type || 'csv';
    renderConnFields(item?.config || {});
    $('#p0ConnResult').innerHTML = '';
    if (item) toast(`正在编辑：${item.name}`);
  }

  function renderConnResult(result) {
    const el = $('#p0ConnResult');
    if (!el) return;
    if (!result) return empty(el, '');
    if (result.ok === false) {
      el.innerHTML = `<div class="p0-alert danger">${esc(result.error || '连接失败')}</div>`;
      return;
    }
    const p = result.preview || result;
    if (!p || !p.columns) {
      el.innerHTML = `<div class="p0-alert success">连接成功${result.rows != null ? `，共 ${result.rows} 行` : ''}。</div>`;
      return;
    }
    el.innerHTML = `<div class="p0-alert success">连接成功：${result.rows ?? p.row_count ?? 0} 行 × ${p.columns.length} 列</div>${table(p.columns, (p.rows || []).map(row => `<tr>${row.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`))}`;
  }

  async function saveConnection() {
    const payload = readConnForm();
    if (!payload.name) return toast('请填写连接名称', 'error');
    const btn = $('#p0ConnSave');
    setBusy(true, btn, '保存中…');
    try {
      const res = await api('/api/connections', { method: 'POST', body: payload });
      toast(`已保存连接：${res.connection.name}`);
      st.editConn = res.connection;
      await refresh();
      fillConnForm(res.connection);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function testConnection() {
    const payload = readConnForm();
    if (!payload.name) payload.name = '未命名连接';
    const btn = $('#p0ConnTest');
    setBusy(true, btn, '测试中…');
    try {
      const res = await api('/api/connection/test', { method: 'POST', body: payload });
      renderConnResult(res);
      toast(res.ok === false ? '连接失败' : '连接成功');
    } catch (exc) {
      renderConnResult({ ok: false, error: exc.message });
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function runConnection(id) {
    const item = st.connections.find(x => x.id === id);
    if (!item) return;
    const btn = $(`[data-cid="${id}"] [data-cact="run"]`);
    setBusy(true, btn, '读取…');
    try {
      const res = await api('/api/connection/run', { method: 'POST', body: { id, name: item.name } });
      applyDataset(res);
      toast(`已读取为数据集：${res.dataset?.name || item.name}`);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function deleteConnection(id) {
    const item = st.connections.find(x => x.id === id);
    if (!item || !confirm(`删除连接「${item.name}」？`)) return;
    try {
      await api(`/api/connection/${encodeURIComponent(id)}`, { method: 'DELETE' });
      toast('连接已删除');
      await refresh();
    } catch (exc) {
      toast(exc.message, 'error');
    }
  }

  /* ---------------------------------------------------------- mapping */
  function defaultMappingRules() {
    return (st.mapColumns || []).map(col => ({
      source: col, target: col, type: 'text', semantic: '', required: false, date_format: '',
    }));
  }

  function renderMappingSelects() {
    const current = selected('p0MapDataset') || S.dataset?.id || '';
    fillSelect('p0MapDataset', st.datasets, 'id', 'name', current, '选择数据集');
    const templates = st.catalog?.mapping_templates || [];
    fillSelect('p0MapTemplate', templates, 'id', 'name', selected('p0MapTemplate'), '选择行业模板');
    const profiles = st.catalog?.mapping_profiles || st.mappings;
    const psel = $('#p0MapProfile');
    if (psel) fillSelect(psel, profiles, 'id', 'name', psel.value, '已保存契约');
  }

  function setMapColumns(columns) {
    st.mapColumns = (columns || []).map(String);
    if (!st.mapColumns.length) {
      empty($('#p0MapRules'), '先导入数据集，再套用模板或自动推断字段。');
      return;
    }
    if (!st.mapRules.length) applyMappingRules(defaultMappingRules());
    else renderMappingRules();
  }

  function applyMappingRules(rules) {
    st.mapRules = (rules || []).map(rule => ({
      source: rule.source || '',
      target: rule.target || rule.source || '',
      type: rule.type || 'text',
      semantic: rule.semantic || '',
      required: !!rule.required,
      date_format: rule.date_format || '',
    }));
    renderMappingRules();
  }

  function renderMappingRules() {
    const el = $('#p0MapRules');
    if (!el) return;
    if (!st.mapColumns.length) return empty(el, '先导入数据集，再套用模板或自动推断字段。');
    if (!st.mapRules.length) return empty(el, '还没有字段规则。可套用模板、自动推断或手动添加。');
    const fieldTypes = st.catalog?.field_types || [];
    const semantics = [
      { id: '', label: '（无）' }, { id: 'id', label: '主键 / 编号' }, { id: 'category', label: '分类' },
      { id: 'date', label: '日期' }, { id: 'amount', label: '金额' }, { id: 'quantity', label: '数量' },
      { id: 'ratio', label: '比例' }, { id: 'text', label: '文本' },
    ];
    el.innerHTML = `<table class="p0-table"><thead><tr>
      <th>源字段</th><th>标准字段</th><th>类型</th><th>语义</th><th>必需</th><th>日期格式</th><th></th>
    </tr></thead><tbody>${st.mapRules.map((rule, i) => `<tr data-mi="${i}">
      <td><select data-mf="source">${options(st.mapColumns, 'value', 'label', rule.source, '')}</select></td>
      <td><input data-mf="target" value="${esc(rule.target)}" placeholder="标准字段名"></td>
      <td><select data-mf="type">${options(fieldTypes, 'id', 'label', rule.type, '')}</select></td>
      <td><select data-mf="semantic">${options(semantics, 'id', 'label', rule.semantic, '')}</select></td>
      <td class="center"><input data-mf="required" type="checkbox" ${rule.required ? 'checked' : ''}></td>
      <td><input data-mf="date_format" value="${esc(rule.date_format)}" placeholder="%Y-%m-%d"></td>
      <td><button class="icon-btn danger" data-mdel="${i}" title="删除">×</button></td>
    </tr>`).join('')}</tbody></table>`;
  }

  function updateMapRule(target) {
    const tr = target.closest('tr[data-mi]');
    if (!tr) return;
    const index = Number(tr.dataset.mi);
    const rule = st.mapRules[index];
    if (!rule) return;
    const key = target.dataset.mf;
    if (!key) return;
    rule[key] = key === 'required' ? target.checked : target.value;
  }

  function mapDatasetId() {
    return selected('p0MapDataset') || S.dataset?.id || '';
  }

  async function loadColumnsFor(el, id, kind) {
    if (!id) return;
    try {
      const data = await api(`/api/dataset/${encodeURIComponent(id)}`);
      const columns = (data.dataset?.column_names || data.columns || []).map(String);
      if (kind === 'map') { st.mapColumns = columns; renderMappingRules(); }
      else { st.qColumns = columns; renderQualityRules(); }
    } catch (exc) {
      toast(exc.message, 'error');
    }
  }

  async function inferMapping() {
    const id = mapDatasetId();
    if (!id) return toast('请先选择数据集', 'error');
    const btn = $('#p0MapInfer');
    setBusy(true, btn, '推断中…');
    try {
      const res = await api('/api/mapping/infer', { method: 'POST', body: { dataset_id: id } });
      applyMappingRules(res.rules || []);
      toast(`已推断 ${res.rules?.length || 0} 个字段`);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function matchMapping() {
    const id = mapDatasetId();
    const template = selected('p0MapTemplate');
    if (!id) return toast('请先选择数据集', 'error');
    if (!template) return toast('请选择行业模板', 'error');
    const btn = $('#p0MapMatch');
    setBusy(true, btn, '匹配中…');
    try {
      const res = await api('/api/mapping/match', { method: 'POST', body: { dataset_id: id, template_id: template } });
      st.mapColumns = st.mapColumns.length ? st.mapColumns : columnNames();
      applyMappingRules(res.rules || []);
      toast(`模板匹配 ${res.matched || 0} 个字段，覆盖率 ${res.coverage ?? 0}%`);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function previewMapping() {
    const id = mapDatasetId();
    if (!id) return toast('请先选择数据集', 'error');
    if (!st.mapRules.length) return toast('还没有字段规则', 'error');
    const btn = $('#p0MapPreview');
    setBusy(true, btn, '预览中…');
    try {
      const res = await api('/api/mapping/preview', { method: 'POST', body: { dataset_id: id, rules: st.mapRules } });
      const p = res.preview || {};
      $('#p0MapLog').innerHTML = `<div class="p0-alert success">预览 ${res.rows ?? p.row_count ?? 0} 行 × ${(res.columns || []).length} 列</div>${table(p.columns || [], (p.rows || []).map(row => `<tr>${row.map(v => `<td>${esc(v)}</td>`).join('')}</tr>`), 'compact')}`;
      toast('映射预览已生成');
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function applyMapping() {
    const id = mapDatasetId();
    if (!id) return toast('请先选择数据集', 'error');
    if (!st.mapRules.length) return toast('还没有字段规则', 'error');
    const btn = $('#p0MapApply');
    setBusy(true, btn, '应用中…');
    try {
      const res = await api('/api/mapping/apply', {
        method: 'POST',
        body: { dataset_id: id, rules: st.mapRules, name: `${artifactName(S.dataset)} · 标准字段` },
      });
      applyDataset(res);
      $('#p0MapLog').innerHTML = `<div class="p0-alert success">已生成数据集：${esc(res.dataset?.name || '映射结果')}</div>`;
      toast('字段契约已应用');
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  function loadMappingProfile() {
    const id = selected('p0MapProfile');
    const profile = (st.catalog?.mapping_profiles || st.mappings || []).find(x => x.id === id);
    if (!profile) return toast('请选择已保存的字段契约', 'error');
    applyMappingRules(profile.rules || []);
    toast(`已载入契约：${profile.name}`);
  }

  async function saveMapping() {
    if (!st.mapRules.length) return toast('还没有字段规则', 'error');
    const name = prompt('保存为字段契约，输入名称：', '我的字段契约');
    if (!name) return;
    try {
      await api('/api/mappings', { method: 'POST', body: { name, rules: st.mapRules, template_id: selected('p0MapTemplate') } });
      toast('字段契约已保存');
      await refresh();
    } catch (exc) {
      toast(exc.message, 'error');
    }
  }

  /* ---------------------------------------------------------- quality */
  function defaultQualityRules() { return []; }

  function renderQualitySelects() {
    const current = selected('p0QDataset') || S.dataset?.id || '';
    fillSelect('p0QDataset', st.datasets, 'id', 'name', current, '选择数据集');
    const templates = st.catalog?.quality?.templates || [];
    fillSelect('p0QTemplate', templates, 'id', 'name', selected('p0QTemplate'), '选择行业质量包');
    const profiles = st.catalog?.quality_profiles || st.qualities;
    const psel = $('#p0QProfile');
    if (psel) fillSelect(psel, profiles, 'id', 'name', psel.value, '已保存规则集');
  }

  function defaultParams(type) {
    if (type === 'range') return { min: '', max: '' };
    if (type === 'in_set') return { values: '' };
    if (type === 'regex') return { pattern: '' };
    if (type === 'max_length') return { max: '' };
    if (type === 'duplicate') return { columns: '' };
    return {};
  }

  function qualityParamsHtml(rule) {
    const p = rule.params || {};
    if (rule.type === 'range') {
      return `<span class="p0-param"><input data-qp="min" type="number" value="${esc(p.min ?? '')}" placeholder="最小"> <input data-qp="max" type="number" value="${esc(p.max ?? '')}" placeholder="最大"></span>`;
    }
    if (rule.type === 'in_set') return `<input data-qp="values" value="${esc(p.values ?? '')}" placeholder="A,B,C">`;
    if (rule.type === 'regex') return `<input data-qp="pattern" value="${esc(p.pattern ?? '')}" placeholder="^[A-Z]{2}\\d+$">`;
    if (rule.type === 'max_length') return `<input data-qp="max" type="number" value="${esc(p.max ?? '')}" placeholder="最大长度">`;
    if (rule.type === 'duplicate') return `<input data-qp="columns" value="${esc(p.columns ?? '')}" placeholder="col1,col2">`;
    return '<span class="muted">无参数</span>';
  }

  function renderQualityRules() {
    const el = $('#p0QRules');
    if (!el) return;
    if (!st.qColumns.length) return empty(el, '先导入数据集，再载入质量包或智能建议。');
    if (!st.qualityRules.length) return empty(el, '还没有质量规则。');
    const ruleTypes = st.catalog?.quality?.types || [];
    const severities = st.catalog?.quality?.severities || [];
    el.innerHTML = `<table class="p0-table"><thead><tr>
      <th>字段</th><th>规则</th><th>级别</th><th>参数</th><th></th>
    </tr></thead><tbody>${st.qualityRules.map((rule, i) => `<tr data-qi="${i}">
      <td><select data-qf="column">${options(st.qColumns, 'value', 'label', rule.column, '选择字段')}</select></td>
      <td><select data-qf="type">${options(ruleTypes, 'id', 'label', rule.type, '')}</select></td>
      <td><select data-qf="severity">${options(severities, 'id', 'label', rule.severity, '')}</select></td>
      <td>${qualityParamsHtml(rule)}</td>
      <td><button class="icon-btn danger" data-qdel="${i}" title="删除">×</button></td>
    </tr>`).join('')}</tbody></table>`;
  }

  function updateQualityRule(target) {
    const tr = target.closest('tr[data-qi]');
    if (!tr) return;
    const rule = st.qualityRules[Number(tr.dataset.qi)];
    if (!rule) return;
    if (target.dataset.qf) {
      rule[target.dataset.qf] = target.value;
      if (target.dataset.qf === 'type') {
        rule.params = defaultParams(target.value);
        renderQualityRules();
      }
    } else if (target.dataset.qp) {
      rule.params = { ...(rule.params || {}), [target.dataset.qp]: target.value };
    }
  }

  function setQualityRules(rules) {
    st.qualityRules = (rules || []).map(rule => ({
      column: rule.column || '',
      type: rule.type || 'not_null',
      severity: rule.severity || 'medium',
      params: rule.params || defaultParams(rule.type),
      message: rule.message || '',
    }));
    renderQualityRules();
  }

  async function loadQualityTemplate() {
    const id = selected('p0QTemplate');
    if (!id) return toast('请选择行业质量包', 'error');
    const tpl = (st.catalog?.quality?.templates || []).find(x => x.id === id);
    if (!tpl) return;
    if (!st.qColumns.length && S.dataset) await loadColumnsFor(null, S.dataset.id, 'quality');
    const cols = new Set(st.qColumns);
    const rules = (tpl.rules || []).filter(rule => cols.has(rule.column));
    setQualityRules(rules);
    toast(`已载入 ${rules.length} 条规则${rules.length < (tpl.rules || []).length ? '（跳过当前数据不存在的字段）' : ''}`);
  }

  async function suggestQuality() {
    const id = selected('p0QDataset') || S.dataset?.id;
    if (!id) return toast('请先选择数据集', 'error');
    const btn = $('#p0QSuggest');
    setBusy(true, btn, '分析中…');
    try {
      const res = await api('/api/quality/suggest', { method: 'POST', body: { dataset_id: id } });
      setQualityRules(res.rules || []);
      toast(`已生成 ${res.rules?.length || 0} 条建议`);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function runQuality() {
    const id = selected('p0QDataset') || S.dataset?.id;
    if (!id) return toast('请先选择数据集', 'error');
    if (!st.qualityRules.length) return toast('还没有质量规则', 'error');
    const btn = $('#p0QRun');
    setBusy(true, btn, '检查中…');
    try {
      const res = await api('/api/quality/run', { method: 'POST', body: { dataset_id: id, rules: st.qualityRules } });
      const q = res.result || {};
      const issueRows = (q.issues || []).map(x => `<tr>
        <td>${esc(x.column)}</td><td>${esc(x.label)}</td><td>${badge(x.severity, x.severity === 'high' ? 'danger' : x.severity === 'medium' ? 'warn' : 'info')}</td>
        <td>${x.failed_count} <small>(${x.failed_pct}%)</small></td><td>${esc(x.message || x.error || '')}</td>
      </tr>`).join('');
      $('#p0QResult').innerHTML = `<div class="p0-score">
        <div><b>${q.score ?? 0}</b><small>质量分</small></div>
        <div><b>${esc(q.grade || '-')}</b><small>评级</small></div>
        <div><b>${q.passed ?? 0}/${q.rules ?? 0}</b><small>通过</small></div>
        <div><b>${q.failed ?? 0}</b><small>问题规则</small></div>
      </div>${issueRows ? table(['字段', '规则', '级别', '异常行', '说明'], issueRows, 'compact') : '<div class="p0-alert success">全部规则通过。</div>'}`;
      toast(`质量检查完成：${q.score ?? 0} 分`);
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  function loadQualityProfile() {
    const id = selected('p0QProfile');
    const profile = (st.catalog?.quality_profiles || st.qualities || []).find(x => x.id === id);
    if (!profile) return toast('请选择已保存的质量规则集', 'error');
    if (!st.qColumns.length && S.dataset) {
      st.qColumns = columnNames();
    }
    setQualityRules(profile.rules || []);
    toast(`已载入规则集：${profile.name}`);
  }

  async function saveQuality() {
    if (!st.qualityRules.length) return toast('还没有质量规则', 'error');
    const name = prompt('保存为质量规则集，输入名称：', '我的质量规则');
    if (!name) return;
    try {
      await api('/api/qualities', { method: 'POST', body: { name, rules: st.qualityRules } });
      toast('质量规则集已保存');
      await refresh();
    } catch (exc) {
      toast(exc.message, 'error');
    }
  }

  /* ---------------------------------------------------------- jobs */
  function renderJobs() {
    renderJobSelects();
    const el = $('#p0JobList');
    if (!el) return;
    if (!st.jobs.length) return empty(el, '还没有定时任务。左侧保存一个任务。');
    el.innerHTML = st.jobs.map(job => `<div class="p0-item" data-jid="${esc(job.id)}">
      <div class="p0-item-main">
        <div class="p0-item-title"><b>${esc(job.name)}</b>${badge(job.enabled ? '启用' : '暂停', job.enabled ? 'success' : 'muted')}</div>
        <small>每 ${esc(job.interval_seconds)} 秒 · ${esc(job.dataset_name || job.name)} · 上次：${esc(job.last_status || '未运行')}</small>
      </div>
      <div class="p0-item-actions">
        <button class="icon-btn" data-jact="run">运行</button>
        <button class="icon-btn" data-jact="toggle">${job.enabled ? '暂停' : '启用'}</button>
        <button class="icon-btn danger" data-jact="del">删除</button>
      </div>
    </div>`).join('');
  }

  function renderJobSelects() {
    fillSelect('p0JobConn', st.connections, 'id', 'name', selected('p0JobConn'), '选择连接');
    fillSelect('p0JobMap', st.mappings, 'id', 'name', selected('p0JobMap'), '不套用字段契约');
    fillSelect('p0JobQuality', st.qualities, 'id', 'name', selected('p0JobQuality'), '不做质量检查');
  }

  function renderRuns() {
    const el = $('#p0JobRuns');
    if (!el) return;
    if (!st.runs.length) return empty(el, '运行任务后显示日志。');
    const rows = st.runs.slice(0, 50).map(run => `<tr>
      <td>${esc(run.started_at || '')}</td><td>${esc(run.job_name || '')}</td>
      <td>${badge(run.status, run.status === 'success' ? 'success' : run.status === 'blocked' ? 'warn' : run.status === 'failed' ? 'danger' : 'info')}</td>
      <td>${run.rows ?? 0}</td><td>${run.quality_score ?? '-'}</td><td>${esc(run.error || '')}</td>
    </tr>`);
    el.innerHTML = table(['时间', '任务', '状态', '行数', '质量分', '错误'], rows, 'compact');
  }

  function renderReports() {
    const grid = $('#p0ReportGrid');
    if (!grid) return;
    fillSelect('p0ReportDataset', st.datasets, 'id', 'name',
      selected('p0ReportDataset') || S.dataset?.id || '', '选择数据集');
    if (!st.reports.length) {
      empty(grid, '没有可用报表模板。');
      return;
    }
    grid.innerHTML = st.reports.map(t => `<article class="p0-report-card">
      <span class="p0-report-industry">${esc(t.industry || '通用')}</span>
      <h4>${esc(t.name)}</h4>
      <p>${esc(t.desc || '')}</p>
      <div class="p0-report-kpis">${(t.kpis || []).map(k => `<span>${esc(k)}</span>`).join('')}</div>
      <div class="row-actions"><button class="btn primary sm" data-rtid="${esc(t.id)}">生成 Excel 报告</button></div>
    </article>`).join('');
  }

  async function generateReport(templateId, btn) {
    const datasetId = selected('p0ReportDataset') || S.dataset?.id;
    if (!datasetId) return toast('先在导入页选择一个数据集', 'error');
    setBusy(true, btn, '生成中…');
    try {
      const res = await api('/api/report/build', {
        method: 'POST',
        body: { dataset_id: datasetId, template_id: templateId },
      });
      const el = $('#p0ReportResult');
      if (el) {
        el.innerHTML = `<div class="p0-report-result-card">
          <div><b>${esc(res.title)}</b><small>${res.charts || 0} 张图表 · ${(res.size / 1024).toFixed(0)} KB · 已保存到 workspace/exports</small></div>
          <a class="btn primary sm" href="${esc(res.download_url)}" download>下载 Excel</a>
        </div>`;
      }
      toast('报表已生成');
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function saveJob() {
    const name = ($('#p0JobName')?.value || '').trim();
    const connection_id = selected('p0JobConn');
    if (!name) return toast('请填写任务名称', 'error');
    if (!connection_id) return toast('请选择数据连接', 'error');
    const btn = $('#p0JobSave');
    setBusy(true, btn, '保存中…');
    try {
      await api('/api/jobs', {
        method: 'POST',
        body: {
          name,
          connection_id,
          mapping_id: selected('p0JobMap'),
          quality_id: selected('p0JobQuality'),
          interval_seconds: Math.max(60, num($('#p0JobInterval')?.value, 3600)),
          dataset_name: ($('#p0JobDataset')?.value || '').trim() || name,
        },
      });
      toast('任务已保存；调度器会在下一周期运行');
      await refresh();
    } catch (exc) {
      toast(exc.message, 'error');
    } finally {
      setBusy(false, btn);
    }
  }

  async function jobAction(id, action) {
    if (!id) return;
    if (action === 'del' && !confirm('删除这个定时任务？')) return;
    try {
      if (action === 'run') {
        const btn = $(`[data-jid="${id}"] [data-jact="run"]`);
        setBusy(true, btn, '运行…');
        const res = await api(`/api/job/${encodeURIComponent(id)}/run`, { method: 'POST' });
        if (res.dataset) applyDataset(res);
        $('#p0JobMsg').innerHTML = `<div class="p0-alert ${res.run?.status === 'success' ? 'success' : 'warn'}">任务${esc(res.run?.status || '完成')}：${res.run?.rows ?? 0} 行${res.run?.quality_score != null ? `，质量 ${res.run.quality_score}` : ''}</div>`;
        setBusy(false, btn);
      } else if (action === 'toggle') {
        await api(`/api/job/${encodeURIComponent(id)}/toggle`, { method: 'POST' });
      } else if (action === 'del') {
        await api(`/api/job/${encodeURIComponent(id)}`, { method: 'DELETE' });
      }
      await refresh();
    } catch (exc) {
      toast(exc.message, 'error');
      const btn = $(`[data-jid="${id}"] [data-jact="run"]`);
      if (btn) setBusy(false, btn);
    }
  }

  /* ---------------------------------------------------------- wiring */
  function showTab(name) {
    $$('.p0-tab').forEach(btn => btn.classList.toggle('active', btn.dataset.p0tab === name));
    $$('.p0-panel').forEach(panel => panel.classList.toggle('active', panel.dataset.p0panel === name));
  }

  function bind() {
    if (st.ready) return;
    st.ready = true;
    $('#p0Reload')?.addEventListener('click', () => refresh());
    $('#p0Tabs')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-p0tab]');
      if (btn) showTab(btn.dataset.p0tab);
    });

    $('#p0ConnTest')?.addEventListener('click', testConnection);
    $('#p0ConnSave')?.addEventListener('click', saveConnection);
    $('#p0ConnRun')?.addEventListener('click', () => {
      const id = st.editConn?.id;
      if (id) runConnection(id); else toast('先保存连接，再读取', 'error');
    });
    $('#p0ConnList')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-cact]');
      if (!btn) return;
      const id = btn.closest('[data-cid]')?.dataset.cid;
      if (btn.dataset.cact === 'edit') fillConnForm(st.connections.find(x => x.id === id));
      if (btn.dataset.cact === 'run') runConnection(id);
      if (btn.dataset.cact === 'del') deleteConnection(id);
    });

    $('#p0MapDataset')?.addEventListener('change', event => loadColumnsFor(null, event.target.value, 'map'));
    $('#p0MapInfer')?.addEventListener('click', inferMapping);
    $('#p0MapMatch')?.addEventListener('click', matchMapping);
    $('#p0MapLoad')?.addEventListener('click', loadMappingProfile);
    $('#p0MapAdd')?.addEventListener('click', () => {
      const source = st.mapColumns.find(c => !st.mapRules.some(r => r.source === c)) || st.mapColumns[0] || '';
      st.mapRules.push({ source, target: source, type: 'text', semantic: '', required: false, date_format: '' });
      renderMappingRules();
    });
    $('#p0MapRules')?.addEventListener('input', event => updateMapRule(event.target));
    $('#p0MapRules')?.addEventListener('change', event => updateMapRule(event.target));
    $('#p0MapRules')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-mdel]');
      if (!btn) return;
      st.mapRules.splice(Number(btn.dataset.mdel), 1);
      renderMappingRules();
    });
    $('#p0MapPreview')?.addEventListener('click', previewMapping);
    $('#p0MapApply')?.addEventListener('click', applyMapping);
    $('#p0MapSave')?.addEventListener('click', saveMapping);

    $('#p0QDataset')?.addEventListener('change', event => loadColumnsFor(null, event.target.value, 'quality'));
    $('#p0QLoad')?.addEventListener('click', loadQualityTemplate);
    $('#p0QSuggest')?.addEventListener('click', suggestQuality);
    $('#p0QLoadProfile')?.addEventListener('click', loadQualityProfile);
    $('#p0QAdd')?.addEventListener('click', () => {
      st.qualityRules.push({ column: st.qColumns[0] || '', type: 'not_null', severity: 'medium', params: {} });
      renderQualityRules();
    });
    $('#p0QRules')?.addEventListener('input', event => updateQualityRule(event.target));
    $('#p0QRules')?.addEventListener('change', event => updateQualityRule(event.target));
    $('#p0QRules')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-qdel]');
      if (!btn) return;
      st.qualityRules.splice(Number(btn.dataset.qdel), 1);
      renderQualityRules();
    });
    $('#p0QRun')?.addEventListener('click', runQuality);
    $('#p0QSave')?.addEventListener('click', saveQuality);

    $('#p0JobSave')?.addEventListener('click', saveJob);
    $('#p0JobRefresh')?.addEventListener('click', async () => {
      try {
        const res = await api('/api/job/runs?limit=50');
        st.runs = res.runs || [];
        renderRuns();
        toast('日志已刷新');
      } catch (exc) { toast(exc.message, 'error'); }
    });
    $('#p0JobList')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-jact]');
      if (btn) jobAction(btn.closest('[data-jid]')?.dataset.jid, btn.dataset.jact);
    });

    $('#p0ReportGrid')?.addEventListener('click', event => {
      const btn = event.target.closest('[data-rtid]');
      if (btn) generateReport(btn.dataset.rtid, btn);
    });
    $('#p0ReportRefresh')?.addEventListener('click', () => refresh());
  }

  async function show() {
    bind();
    await refresh();
    if (S.dataset?.id) {
      st.mapColumns = columnNames();
      st.qColumns = columnNames();
      fillSelect('p0MapDataset', st.datasets, 'id', 'name', S.dataset.id, '选择数据集');
      fillSelect('p0QDataset', st.datasets, 'id', 'name', S.dataset.id, '选择数据集');
      fillSelect('p0ReportDataset', st.datasets, 'id', 'name', S.dataset.id, '选择数据集');
      renderMappingRules();
      renderQualityRules();
    }
  }

  function onDataset(dataset) {
    if (!dataset) return;
    st.mapColumns = columnNames();
    st.qColumns = columnNames();
    if (!st.mapRules.length) st.mapRules = defaultMappingRules();
    if ($('#page-p0')?.classList.contains('active')) {
      fillSelect('p0MapDataset', st.datasets, 'id', 'name', dataset.id, '选择数据集');
      fillSelect('p0QDataset', st.datasets, 'id', 'name', dataset.id, '选择数据集');
      fillSelect('p0ReportDataset', st.datasets, 'id', 'name', dataset.id, '选择数据集');
      renderMappingRules();
      renderQualityRules();
    }
  }

  window.P0 = { show, onDataset, refresh };
})();
