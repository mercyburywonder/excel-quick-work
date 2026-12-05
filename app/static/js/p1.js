/* P1 语义层 / 场景版本 / 治理与审计 / Excel 任务窗格入口 */
(() => {
  const $ = (s, r = document) => r.querySelector(s);
  const $$ = (s, r = document) => Array.from(r.querySelectorAll(s));
  const esc = (s) => String(s ?? '').replace(/[&<>"']/g, (m) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[m]));
  const api = (url, opts) => window.DF.api(url, opts);
  const toast = (m, t) => window.DF.toast(m, t);
  const S = {
    loaded: false, tab: 'metrics', catalog: null, metrics: [], formulas: [],
    datasets: [], scenarios: [], security: null, findings: [], dataset: null,
  };

  function fmt(v, format) {
    if (v === null || v === undefined || Number.isNaN(Number(v))) return '—';
    const n = Number(v);
    if (format === 'currency') return '¥' + n.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
    if (format === 'percent') return (n * 100).toFixed(1) + '%';
    return n.toLocaleString('zh-CN', { maximumFractionDigits: 2 });
  }

  function currentDataset() {
    return S.dataset || window.DF.S.dataset || null;
  }

  function activeTab(name) {
    S.tab = name;
    $$('#p1Tabs .p0-tab').forEach((b) => b.classList.toggle('active', b.dataset.p1tab === name));
    $$('[data-p1panel]').forEach((p) => p.classList.toggle('active', p.dataset.p1panel === name));
  }

  async function loadDatasets() {
    const data = await api('/api/datasets');
    S.datasets = data.datasets || [];
    const options = S.datasets.map((d) => `<option value="${esc(d.id)}">${esc(d.name)} · ${d.rows} 行</option>`).join('');
    ['#p1MetricDataset', '#p1ScenarioDataset', '#p1CompareDataset'].forEach((sel) => {
      const el = $(sel); if (!el) return;
      el.innerHTML = options || '<option value="">暂无数据集</option>';
      const cur = currentDataset();
      if (cur && S.datasets.some((d) => d.id === cur.id)) el.value = cur.id;
    });
  }

  function roleLabel(role) {
    const roles = (S.security && S.security.roles) || [];
    const hit = roles.find((r) => r.id === role);
    const short = { owner: '所有者', analyst: '分析师', viewer: '只读' };
    return short[role] || (hit ? hit.name : (role || '所有者'));
  }

  function renderSummary() {
    const c = S.catalog || {};
    const m = c.metrics || {};
    $('#p1CountMetrics').textContent = (m.builtin_count || 0) + (m.custom_count || 0);
    $('#p1CountFormulas').textContent = (c.formulas || []).length;
    $('#p1CountScenarios').textContent = S.scenarios.length;
    $('#p1Role').textContent = roleLabel(S.security && S.security.role);
  }

  function renderMetrics() {
    const ind = $('#p1MetricIndustry').value;
    const all = (S.catalog && S.catalog.metrics && S.catalog.metrics.metrics) || [];
    const items = ind ? all.filter((x) => !x.industry || x.industry === ind) : all;
    $('#p1MetricHint').textContent = `${items.length} 个指标`;
    $('#p1MetricList').innerHTML = items.length ? items.map((m) => `
      <div class="p1-metric-item">
        <div><b>${esc(m.name)}</b><small>${esc(m.industry || 'generic')} · ${esc(m.formula)}</small></div>
        <div class="p1-metric-meta"><span>${esc(m.unit || '')}</span><em>${esc(m.owner || '')}</em></div>
      </div>`).join('') : '<div class="empty">该行业还没有指标。</div>';
    $('#p1FormulaList').innerHTML = (S.formulas || []).map((f) => `
      <div class="p1-formula-item">
        <div class="p1-formula-head"><b>${esc(f.name)}</b><span class="tag">${esc(f.kind)}</span></div>
        <pre>${esc(f.formula)}</pre>
        <small>${esc(f.description || '')}</small>
      </div>`).join('') || '<div class="empty">暂无公式模板。</div>';
  }

  function renderEval(results) {
    if (!results || !results.length) {
      $('#p1MetricEvalList').innerHTML = '<div class="empty">没有可计算的指标。</div>'; return;
    }
    $('#p1MetricEvalList').innerHTML = results.map((r) => `
      <div class="p1-eval-item ${r.error ? 'is-error' : ''}">
        <div><b>${esc(r.name)}</b><small>${esc(r.formula)}</small></div>
        <div class="p1-eval-value">${r.error ? '—' : fmt(r.value, r.format)}<small>${r.error ? esc(r.error) : esc(r.unit || '')}</small></div>
      </div>`).join('');
  }

  function renderScenarios() {
    $('#p1CountScenarios').textContent = S.scenarios.length;
    const options = S.scenarios.map((s) => `<option value="${esc(s.id)}">${esc(s.label)} · ${esc(s.created_at || '')}</option>`).join('');
    $('#p1CompareSnapshot').innerHTML = options || '<option value="">暂无快照</option>';
    $('#p1ScenarioList').innerHTML = S.scenarios.length ? S.scenarios.map((s) => `
      <div class="p1-scenario-item">
        <div class="p1-scenario-main">
          <b>${esc(s.label)} ${s.locked ? '<span class="tag">已锁定</span>' : ''}</b>
          <small>${esc(s.created_at)} · ${s.stats ? s.stats.rows : 0} 行 · ${s.stats ? s.stats.columns : 0} 列</small>
          ${s.note ? `<p>${esc(s.note)}</p>` : ''}
        </div>
        <div class="p1-scenario-actions">
          <button class="btn ghost sm" data-snap-compare="${esc(s.id)}">对比</button>
          <button class="btn ghost sm" data-snap-lock="${esc(s.id)}" data-locked="${s.locked ? '1' : '0'}">${s.locked ? '解锁' : '锁定'}</button>
          <button class="btn ghost sm" data-snap-restore="${esc(s.id)}">恢复</button>
          <button class="btn ghost sm danger" data-snap-delete="${esc(s.id)}">删除</button>
        </div>
      </div>`).join('') : '<div class="empty">还没有场景快照。</div>';
  }

  function renderCompare(data) {
    if (!data) { $('#p1CompareResult').innerHTML = '<div class="empty">先选择快照并对比。</div>'; return; }
    const before = data.before || {}, after = data.after || {};
    const diffs = data.numeric_diff || [];
    $('#p1CompareHint').textContent = `${data.snapshot ? data.snapshot.label : '快照'} → 当前`;
    $('#p1CompareResult').innerHTML = `
      <div class="p1-compare-grid">
        <div><small>行数</small><b>${before.rows ?? '—'} → ${after.rows ?? '—'}</b><em>${data.rows_delta >= 0 ? '+' : ''}${data.rows_delta}</em></div>
        <div><small>缺失值</small><b>${before.missing ?? '—'} → ${after.missing ?? '—'}</b></div>
        <div><small>重复行</small><b>${before.duplicates ?? '—'} → ${after.duplicates ?? '—'}</b></div>
      </div>
      <div class="table-wrap p1-diff-table">
        <table><thead><tr><th>数值字段</th><th>快照</th><th>当前</th><th>变化</th></tr></thead><tbody>
        ${diffs.length ? diffs.map((d) => `<tr><td>${esc(d.column)}</td><td>${fmt(d.before)}</td><td>${fmt(d.after)}</td><td>${d.delta === null ? '—' : (d.delta >= 0 ? '+' : '') + fmt(d.delta)}</td></tr>`).join('') : '<tr><td colspan="4" class="muted">没有共同数值字段。</td></tr>'}
        </tbody></table>
      </div>`;
  }

  function renderSecurity() {
    const sec = S.security || {};
    $('#p1Role').textContent = roleLabel(sec.role);
    $('#p1SecurityRole').innerHTML = (sec.roles || []).map((r) => `<option value="${esc(r.id)}" ${r.id === sec.role ? 'selected' : ''}>${esc(r.name)}</option>`).join('');
    $('#p1Watermark').value = sec.watermark || '';
    const audit = sec.audit || [];
    $('#p1AuditList').innerHTML = audit.length ? audit.map((a) => `
      <div class="p1-audit-item"><b>${esc(a.action || a.path)}</b><small>${esc(a.time)} · ${esc(a.actor || '')} · ${a.status || ''}</small></div>`).join('') : '<div class="empty">暂无审计记录。</div>';
  }

  function renderFindings() {
    const list = $('#p1PiiList');
    if (!S.findings.length) {
      list.innerHTML = '<div class="empty">未发现明显的姓名、电话、邮箱、证件、银行卡或地址字段。</div>'; return;
    }
    list.innerHTML = S.findings.map((f) => `
      <div class="p1-pii-item">
        <div><b>${esc(f.column)}</b><small>${esc(f.kind)} · ${esc(f.confidence)} · ${f.hits} 个命中</small></div>
        <div class="p1-pii-samples">${(f.samples || []).map((x) => `<code>${esc(x)}</code>`).join('')}</div>
      </div>`).join('');
  }

  async function refresh() {
    try {
      const [cat, sec] = await Promise.all([api('/api/p1/catalog'), api('/api/security')]);
      S.catalog = cat;
      S.metrics = (cat.metrics && cat.metrics.metrics) || [];
      S.formulas = cat.formulas || [];
      S.scenarios = cat.scenarios || [];
      S.security = sec;
      if (!$('#p1MetricIndustry').options.length) {
        const inds = (cat.metrics && cat.metrics.industries) || [];
        $('#p1MetricIndustry').innerHTML = '<option value="">全部行业</option>' + inds.map((i) => `<option value="${esc(i.id)}">${esc(i.name)}</option>`).join('');
        $('#p1MetricIndustryNew').innerHTML = inds.map((i) => `<option value="${esc(i.id)}">${esc(i.name)}</option>`).join('');
      }
      await loadDatasets();
      renderSummary(); renderMetrics(); renderScenarios(); renderSecurity(); renderFindings();
      S.loaded = true;
    } catch (err) {
      toast(err.message || 'P1 数据加载失败', 'bad');
    }
  }

  async function evaluate() {
    const ds = $('#p1MetricDataset').value || (currentDataset() && currentDataset().id);
    if (!ds) return toast('先导入数据集', 'bad');
    try {
      const data = await api('/api/metrics/evaluate', { method: 'POST', body: { dataset_id: ds } });
      renderEval(data.metrics || []);
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function saveMetric() {
    const payload = {
      name: $('#p1MetricName').value.trim(),
      industry: $('#p1MetricIndustryNew').value,
      formula: $('#p1MetricFormula').value.trim(),
      unit: $('#p1MetricUnit').value.trim(),
      format: /%|率/.test($('#p1MetricUnit').value) ? 'percent' : 'number',
    };
    if (!payload.name || !payload.formula) return toast('名称和公式都要填写', 'bad');
    try {
      await api('/api/metrics', { method: 'POST', body: payload });
      toast('指标已保存', 'ok');
      $('#p1MetricFormula').value = '';
      await refresh();
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function saveScenario() {
    const ds = $('#p1ScenarioDataset').value || (currentDataset() && currentDataset().id);
    const label = $('#p1ScenarioLabel').value.trim();
    if (!ds) return toast('先导入数据集', 'bad');
    if (!label) return toast('填写场景名称', 'bad');
    try {
      await api('/api/scenarios', { method: 'POST', body: { dataset_id: ds, label, note: $('#p1ScenarioNote').value.trim() } });
      $('#p1ScenarioLabel').value = '';
      $('#p1ScenarioMsg').textContent = `已保存场景：${label}`;
      await refresh();
      toast('场景已保存', 'ok');
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function compareScenario(id) {
    const ds = $('#p1CompareDataset').value || (currentDataset() && currentDataset().id);
    if (!ds) return toast('先选择当前数据集', 'bad');
    try {
      const data = await api(`/api/scenario/${id}/compare`, { method: 'POST', body: { dataset_id: ds } });
      renderCompare(data);
      activeTab('scenarios');
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function restoreScenario(id) {
    try {
      const data = await api(`/api/scenario/${id}/restore`, { method: 'POST', body: {} });
      const ds = data.dataset;
      if (ds && ds.id) {
        const payload = await api(`/api/dataset/${ds.id}`);
        window.DF.applyDataset(payload);
        toast('场景已恢复为新数据集', 'ok');
      }
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function toggleLock(id, locked) {
    try { await api(`/api/scenario/${id}/lock`, { method: 'POST', body: { locked: !locked } }); await refresh(); }
    catch (err) { toast(err.message, 'bad'); }
  }

  async function deleteScenario(id) {
    if (!confirm('删除这个场景快照？锁定快照需先解锁。')) return;
    try { await api(`/api/scenario/${id}`, { method: 'DELETE' }); await refresh(); toast('已删除', 'ok'); }
    catch (err) { toast(err.message, 'bad'); }
  }

  async function scanPii() {
    const ds = currentDataset();
    if (!ds) return toast('先导入数据集', 'bad');
    try {
      const data = await api('/api/security/scan', { method: 'POST', body: { dataset_id: ds.id } });
      S.findings = data.findings || [];
      renderFindings();
      toast(`发现 ${S.findings.length} 个疑似敏感字段`, S.findings.length ? 'ok' : 'info');
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function maskPii() {
    const ds = currentDataset();
    if (!ds) return toast('先导入数据集', 'bad');
    if (!S.findings.length) return toast('先扫描 PII', 'bad');
    try {
      const data = await api('/api/security/mask', { method: 'POST', body: { dataset_id: ds.id, columns: S.findings.map((f) => f.column) } });
      if (data.dataset && data.dataset.id) {
        const payload = await api(`/api/dataset/${data.dataset.id}`);
        window.DF.applyDataset(payload);
      }
      toast('已生成脱敏数据集', 'ok');
    } catch (err) { toast(err.message, 'bad'); }
  }

  async function saveSecurity() {
    try {
      await api('/api/security', { method: 'POST', body: { role: $('#p1SecurityRole').value, watermark: $('#p1Watermark').value } });
      toast('治理设置已保存', 'ok');
      await refresh();
    } catch (err) { toast(err.message, 'bad'); }
  }

  function bind() {
    $('#p1Reload').addEventListener('click', refresh);
    $$('#p1Tabs .p0-tab').forEach((b) => b.addEventListener('click', () => activeTab(b.dataset.p1tab)));
    $('#p1MetricIndustry').addEventListener('change', renderMetrics);
    $('#p1MetricLoad').addEventListener('click', renderMetrics);
    $('#p1MetricEval').addEventListener('click', evaluate);
    $('#p1MetricSave').addEventListener('click', saveMetric);
    $('#p1ScenarioSave').addEventListener('click', saveScenario);
    $('#p1CompareRun').addEventListener('click', () => {
      const id = $('#p1CompareSnapshot').value;
      if (id) compareScenario(id);
    });
    $('#p1SecuritySave').addEventListener('click', saveSecurity);
    $('#p1SecurityScan').addEventListener('click', scanPii);
    $('#p1SecurityMask').addEventListener('click', maskPii);
    $('#p1ScenarioList').addEventListener('click', (e) => {
      const b = e.target.closest('button'); if (!b) return;
      if (b.dataset.snapCompare) compareScenario(b.dataset.snapCompare);
      if (b.dataset.snapLock) toggleLock(b.dataset.snapLock, b.dataset.locked === '1');
      if (b.dataset.snapRestore) restoreScenario(b.dataset.snapRestore);
      if (b.dataset.snapDelete) deleteScenario(b.dataset.snapDelete);
    });
  }

  window.P1 = {
    show() { if (!S.loaded) refresh(); else loadDatasets().then(() => { renderSummary(); renderScenarios(); }).catch(() => {}); },
    onDataset(ds) { S.dataset = ds; $('#p1Role').textContent = roleLabel(S.security && S.security.role); },
    refresh,
  };

  document.addEventListener('DOMContentLoaded', () => { bind(); });
})();
