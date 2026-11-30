/* global tableau */
(function () {
  'use strict';

  const VERSION = 'v6';
  const DATE_PARTS = ['YEAR', 'QUARTER', 'MONTH', 'WEEK', 'DAY', 'HOUR', 'MINUTE', 'SECOND'];
  const TEXT_TYPES = ['string', 'bool', 'date', 'date-time'];
  const LS_KEY = 'kpitable.cfg';

  const statusEl = document.getElementById('status');
  const wrapEl = document.getElementById('table-wrap');

  let lastTable = null;      // normalized table currently on screen
  let params = [];           // worksheet parameters
  let paramsNote = '';       // why params are empty, if they are
  let cfg = { rules: [], headerParams: {} };
  let saveMsg = '';
  let saveTimer = null;
  let panelEl = null;
  const listened = {};

  // ---------- helpers ----------
  function setStatus(message) { statusEl.textContent = message; }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  function cellText(dv) {
    if (dv == null) return '';
    if (typeof dv === 'object' && 'formattedValue' in dv) return dv.formattedValue == null ? '' : String(dv.formattedValue);
    if (typeof dv === 'object' && 'value' in dv) return dv.value == null ? '' : String(dv.value);
    return String(dv);
  }

  // Raw numeric value (not the formatted text), so rules compare real numbers.
  function cellNum(dv) {
    if (dv == null) return null;
    const v = (typeof dv === 'object' && 'value' in dv) ? dv.value : dv;
    if (typeof v === 'number') return Number.isFinite(v) ? v : null;
    if (v == null || v === '') return null;
    const n = Number(String(v).replace(/[,\s€$£%]/g, '').replace(/\((.*)\)/, '-$1'));
    return Number.isFinite(n) ? n : null;
  }

  function makeCell(dv) { return { t: cellText(dv), n: cellNum(dv) }; }
  function textCell(t) { return { t: t, n: null }; }

  function columnName(c, i) { return c.fieldName || c.caption || c.name || ('Field ' + (i + 1)); }

  // ---------- Marks card order ----------
  async function getSpecFields(worksheet) {
    try {
      const spec = await worksheet.getVisualSpecificationAsync();
      const marks = spec.marksSpecifications[spec.activeMarksSpecificationIndex];
      const seen = {};
      return (marks.encodings || [])
        .filter((e) => e.field && !seen[e.field.name] && (seen[e.field.name] = true))
        .map((e) => ({ name: e.field.name, role: e.field.role }));
    } catch (err) {
      console.warn('Could not read visual specification', err);
      return [];
    }
  }

  function findSpec(specFields, name) {
    const lower = String(name).toLowerCase();
    const idx = specFields.findIndex((f) => String(f.name).toLowerCase() === lower);
    return idx < 0 ? null : { pos: idx, role: specFields[idx].role };
  }

  function byPos(a, b) { return (a.pos - b.pos) || (a.i - b.i); }

  // ---------- build the wide table ----------
  function normalize(columns, rows, specFields) {
    const names = columns.map(columnName);
    const mnIdx = names.findIndex((n) => n.toLowerCase() === 'measure names');
    const mvIdx = names.findIndex((n) => n.toLowerCase() === 'measure values');
    const pos = (i) => {
      const s = findSpec(specFields, names[i]);
      if (s) return s.pos;
      const m = /^([A-Z]+)\(/i.exec(names[i]);
      const rank = m ? DATE_PARTS.indexOf(m[1].toUpperCase()) : -1;
      return 1e6 + (rank < 0 ? 99 : rank);
    };
    let table;

    if (mnIdx >= 0 && mvIdx >= 0) {
      const dimIdx = names.map((_, i) => ({ i: i, pos: pos(i) }))
        .filter((o) => o.i !== mnIdx && o.i !== mvIdx).sort(byPos).map((o) => o.i);
      const measureOrder = [];
      const groups = new Map();
      rows.forEach((row) => {
        const dims = dimIdx.map((i) => cellText(row[i]));
        const key = JSON.stringify(dims);
        const measure = cellText(row[mnIdx]);
        if (measureOrder.indexOf(measure) === -1) measureOrder.push(measure);
        let g = groups.get(key);
        if (!g) { g = { dims: dims, values: {} }; groups.set(key, g); }
        g.values[measure] = makeCell(row[mvIdx]);
      });
      table = {
        headers: dimIdx.map((i) => names[i]).concat(measureOrder),
        isMeasure: dimIdx.map(() => false).concat(measureOrder.map(() => true)),
        rows: Array.from(groups.values()).map((g) =>
          g.dims.map(textCell).concat(measureOrder.map((m) => (m in g.values ? g.values[m] : textCell('')))))
      };
    } else {
      const dims = [];
      const measures = [];
      columns.forEach((c, i) => {
        const s = findSpec(specFields, names[i]);
        const isDim = s && s.role ? s.role === 'dimension' : TEXT_TYPES.indexOf(c.dataType) >= 0;
        (isDim ? dims : measures).push({ i: i, pos: pos(i) });
      });
      dims.sort(byPos);
      measures.sort(byPos);
      const order = dims.concat(measures).map((o) => o.i);
      const measureSet = {};
      measures.forEach((m) => { measureSet[m.i] = true; });
      table = {
        headers: order.map((i) => names[i]),
        isMeasure: order.map((i) => !!measureSet[i]),
        rows: rows.map((row) => order.map((i) => (measureSet[i] ? makeCell(row[i]) : textCell(cellText(row[i])))))
      };
    }

    table.isTotal = table.rows.map((row) => {
      const label = row.filter((_, i) => !table.isMeasure[i]).map((c) => c.t).join(' ');
      return /(^|\s)(grand\s+total|total)(\s|$)/i.test(label);
    });
    return table;
  }

  // ---------- conditional formatting ----------
  function hexToRgb(h) {
    let s = String(h || '').replace('#', '');
    if (s.length === 3) s = s.split('').map((c) => c + c).join('');
    if (!/^[0-9a-f]{6}$/i.test(s)) return [255, 255, 255];
    const n = parseInt(s, 16);
    return [(n >> 16) & 255, (n >> 8) & 255, n & 255];
  }
  function rgbCss(c) { return 'rgb(' + c.map(Math.round).join(',') + ')'; }
  function mix(a, b, t) { return a.map((x, i) => x + (b[i] - x) * t); }
  function textOn(rgb) {
    return (0.299 * rgb[0] + 0.587 * rgb[1] + 0.114 * rgb[2]) / 255 > 0.6 ? '#242238' : '#ffffff';
  }
  function paintRgb(rgb) { return { bg: rgbCss(rgb), fg: textOn(rgb) }; }
  function paintHex(h) { return paintRgb(hexToRgb(h)); }

  function matchStep(s, v) {
    if (s.v === '' || s.v == null) return false;
    const a = Number(s.v);
    if (Number.isNaN(a)) return false;
    switch (s.op) {
      case '>': return v > a;
      case '>=': return v >= a;
      case '<': return v < a;
      case '<=': return v <= a;
      case '=': return v === a;
      case 'between': {
        if (s.v2 === '' || s.v2 == null || Number.isNaN(Number(s.v2))) return false;
        const b = Number(s.v2);
        return v >= Math.min(a, b) && v <= Math.max(a, b);
      }
      default: return false;
    }
  }

  // Returns styles[row][col] = {bg, fg} | null. Later rules override earlier ones.
  function computeStyles(table, rules) {
    const styles = table.rows.map(() => new Array(table.headers.length).fill(null));
    (rules || []).forEach((rule) => {
      table.headers.forEach((h, c) => {
        if (!table.isMeasure[c] || !(rule.column === '*' || rule.column === h)) return;
        const items = [];
        table.rows.forEach((row, r) => {
          if (table.isTotal[r]) return;
          if (row[c].n != null) items.push({ r: r, v: row[c].n });
        });
        if (!items.length) return;

        if (rule.type === 'topbottom') {
          const n = Math.max(0, Number(rule.n) || 0);
          let count = rule.kind === 'percent' ? Math.ceil(items.length * Math.min(n, 100) / 100) : Math.floor(n);
          count = Math.min(count, items.length);
          if (count < 1) return;
          const bottom = rule.mode === 'bottom';
          const sorted = items.map((x) => x.v).sort((a, b) => (bottom ? a - b : b - a));
          const cutoff = sorted[count - 1];
          const p = paintHex(rule.color);
          items.forEach((it) => { if (bottom ? it.v <= cutoff : it.v >= cutoff) styles[it.r][c] = p; });
        } else if (rule.type === 'scale') {
          let min = Infinity;
          let max = -Infinity;
          items.forEach((it) => { if (it.v < min) min = it.v; if (it.v > max) max = it.v; });
          const lo = hexToRgb(rule.low);
          const hi = hexToRgb(rule.high);
          const mid = rule.useMid ? hexToRgb(rule.mid) : null;
          items.forEach((it) => {
            const t = max === min ? 0.5 : (it.v - min) / (max - min);
            const rgb = mid ? (t < 0.5 ? mix(lo, mid, t * 2) : mix(mid, hi, (t - 0.5) * 2)) : mix(lo, hi, t);
            styles[it.r][c] = paintRgb(rgb);
          });
        } else if (rule.type === 'threshold') {
          items.forEach((it) => {
            for (let k = 0; k < (rule.steps || []).length; k++) {
              if (matchStep(rule.steps[k], it.v)) { styles[it.r][c] = paintHex(rule.steps[k].color); break; }
            }
          });
        }
      });
    });
    return styles;
  }

  // ---------- header labels from parameters ----------
  function headerLabel(name) {
    const pname = cfg.headerParams[name];
    if (!pname) return name;
    const p = params.find((x) => x.name === pname);
    if (!p || !p.currentValue) return name;
    const cv = p.currentValue;
    const text = cv.formattedValue != null && cv.formattedValue !== '' ? cv.formattedValue : cv.value;
    return text == null || text === '' ? name : String(text);
  }

  // ---------- table rendering ----------
  function drawTable() {
    if (!lastTable) return;
    const t = lastTable;
    const styles = computeStyles(t, cfg.rules);
    const head = t.headers.map((h) => '<th>' + escapeHtml(headerLabel(h)) + '</th>').join('');
    const body = t.rows.map((row, r) => {
      const cells = row.map((cell, c) => {
        const s = styles[r][c];
        const style = s ? ' style="background:' + s.bg + ';color:' + s.fg + '"' : '';
        return '<td' + style + '>' + escapeHtml(cell.t) + '</td>';
      }).join('');
      return '<tr class="' + (t.isTotal[r] ? 'total-row' : '') + '">' + cells + '</tr>';
    }).join('');
    wrapEl.innerHTML = '<table><thead><tr>' + head + '</tr></thead><tbody>' + body + '</tbody></table>';
    setStatus(VERSION + ' · ' + t.rows.length + ' rows · ' + t.headers.length + ' columns');
  }

  function renderTable(dataTable, specFields) {
    const columns = dataTable.columns || [];
    if (!columns.length) {
      lastTable = null;
      wrapEl.innerHTML = '<div class="empty"><strong>No fields assigned</strong><span>Drag fields onto the Data tile in the Marks card.</span></div>';
      setStatus('Waiting for fields');
      return;
    }
    lastTable = normalize(columns, dataTable.data || [], specFields);
    drawTable();
    if (panelEl && !panelEl.hidden) renderPanel();
  }

  // ---------- settings storage ----------
  function loadCfg() {
    let raw = null;
    try { raw = tableau.extensions.settings.get('cfg'); } catch (e) { /* ignore */ }
    if (!raw) { try { raw = localStorage.getItem(LS_KEY); } catch (e) { /* ignore */ } }
    if (raw) {
      try {
        const o = JSON.parse(raw);
        cfg = { rules: Array.isArray(o.rules) ? o.rules : [], headerParams: o.headerParams || {} };
      } catch (e) { /* ignore bad json */ }
    }
  }

  function saveCfg() {
    clearTimeout(saveTimer);
    saveTimer = setTimeout(async () => {
      const json = JSON.stringify(cfg);
      let wb = false;
      let local = false;
      try {
        tableau.extensions.settings.set('cfg', json);
        await tableau.extensions.settings.saveAsync();
        wb = true;
      } catch (e) { console.warn('Workbook settings not saved', e); }
      try { localStorage.setItem(LS_KEY, json); local = true; } catch (e) { /* ignore */ }
      saveMsg = wb ? 'Saved with the workbook.' : (local ? 'Saved in this browser only (not with the workbook).' : 'Not saved: changes last until reload.');
      const el = document.getElementById('kpi-savemsg');
      if (el) el.textContent = saveMsg;
    }, 400);
  }

  // ---------- settings panel ----------
  function uid() { return 'r' + Date.now().toString(36) + Math.random().toString(36).slice(2, 5); }

  function defaultRule(type, column) {
    const base = { id: uid(), column: column || '*', type: type };
    if (type === 'topbottom') return Object.assign(base, { mode: 'top', kind: 'number', n: 3, color: '#c9ebd8' });
    if (type === 'scale') return Object.assign(base, { low: '#f6cdd1', mid: '#ffffff', high: '#c9ebd8', useMid: false });
    return Object.assign(base, { type: 'threshold', steps: [{ op: '<', v: '', v2: '', color: '#f6cdd1' }] });
  }

  function opt(value, label, selected) {
    return '<option value="' + escapeHtml(value) + '"' + (selected ? ' selected' : '') + '>' + escapeHtml(label) + '</option>';
  }

  function ruleHtml(rule, measures) {
    const id = escapeHtml(rule.id);
    const f = (field, extra) => 'data-rule="' + id + '" data-field="' + field + '"' + (extra || '');
    const colOpts = opt('*', 'All measures', rule.column === '*') +
      measures.map((m) => opt(m, m, rule.column === m)).join('') +
      (rule.column !== '*' && measures.indexOf(rule.column) < 0 ? opt(rule.column, rule.column + ' (not on sheet)', true) : '');
    const typeOpts = opt('topbottom', 'Top / bottom', rule.type === 'topbottom') +
      opt('scale', 'Gradual (color scale)', rule.type === 'scale') +
      opt('threshold', 'Thresholds', rule.type === 'threshold');
    let inner = '';

    if (rule.type === 'topbottom') {
      inner = '<div class="kpi-row">' +
        '<select ' + f('mode') + '>' + opt('top', 'Top', rule.mode === 'top') + opt('bottom', 'Bottom', rule.mode === 'bottom') + '</select>' +
        '<input type="number" min="0" class="kpi-num" ' + f('n') + ' value="' + escapeHtml(rule.n) + '">' +
        '<select ' + f('kind') + '>' + opt('number', 'items', rule.kind === 'number') + opt('percent', '%', rule.kind === 'percent') + '</select>' +
        '<input type="color" ' + f('color') + ' value="' + escapeHtml(rule.color) + '"></div>';
    } else if (rule.type === 'scale') {
      inner = '<div class="kpi-row"><label>Low <input type="color" ' + f('low') + ' value="' + escapeHtml(rule.low) + '"></label>' +
        '<label><input type="checkbox" ' + f('useMid') + (rule.useMid ? ' checked' : '') + '> Mid ' +
        '<input type="color" ' + f('mid') + ' value="' + escapeHtml(rule.mid) + '"' + (rule.useMid ? '' : ' disabled') + '></label>' +
        '<label>High <input type="color" ' + f('high') + ' value="' + escapeHtml(rule.high) + '"></label></div>';
    } else {
      inner = (rule.steps || []).map((s, k) => {
        const sf = (field) => 'data-rule="' + id + '" data-step="' + k + '" data-field="' + field + '"';
        return '<div class="kpi-row">' +
          '<select ' + sf('op') + '>' + ['>', '>=', '<', '<=', '=', 'between'].map((o) => opt(o, o, s.op === o)).join('') + '</select>' +
          '<input type="number" step="any" class="kpi-num" ' + sf('v') + ' value="' + escapeHtml(s.v) + '">' +
          (s.op === 'between' ? '<span>and</span><input type="number" step="any" class="kpi-num" ' + sf('v2') + ' value="' + escapeHtml(s.v2) + '">' : '') +
          '<input type="color" ' + sf('color') + ' value="' + escapeHtml(s.color) + '">' +
          '<button class="kpi-x" data-action="del-step" data-rule="' + id + '" data-step="' + k + '" title="Remove threshold">×</button></div>';
      }).join('') +
        '<button class="kpi-link" data-action="add-step" data-rule="' + id + '">+ Add threshold</button>' +
        '<div class="kpi-hint">First matching threshold wins. Values are the raw numbers (10% is 0.1).</div>';
    }

    return '<div class="kpi-rule"><div class="kpi-row">' +
      '<select ' + f('column') + '>' + colOpts + '</select>' +
      '<select ' + f('type') + '>' + typeOpts + '</select>' +
      '<button class="kpi-x" data-action="del-rule" data-rule="' + id + '" title="Remove rule">×</button></div>' + inner + '</div>';
  }

  function renderPanel() {
    if (!panelEl) return;
    const headers = lastTable ? lastTable.headers : [];
    const measures = lastTable ? headers.filter((_, i) => lastTable.isMeasure[i]) : [];

    const rules = cfg.rules.length
      ? cfg.rules.map((r) => ruleHtml(r, measures)).join('')
      : '<div class="kpi-hint">No rules yet. With no rules every value uses the same text color.</div>';

    let hp;
    if (!params.length) {
      hp = '<div class="kpi-hint">' + escapeHtml(paramsNote || 'No parameters found on this worksheet.') + '</div>';
    } else {
      hp = headers.map((h) => '<div class="kpi-row"><span class="kpi-col">' + escapeHtml(h) + '</span>' +
        '<select data-hp="' + escapeHtml(h) + '">' + opt('', 'Own name', !cfg.headerParams[h]) +
        params.map((p) => opt(p.name, 'Parameter: ' + p.name, cfg.headerParams[h] === p.name)).join('') +
        '</select></div>').join('');
    }

    panelEl.innerHTML =
      '<div class="kpi-panel-head"><strong>Settings</strong><button class="kpi-x" data-action="close" title="Close">×</button></div>' +
      '<h3>Conditional formatting</h3>' + rules +
      '<button class="kpi-link" data-action="add-rule">+ Add rule</button>' +
      '<h3>Header names from parameters</h3>' +
      '<div class="kpi-hint">Show the parameter\'s selected value as the column title.</div>' + hp +
      '<div class="kpi-hint" id="kpi-savemsg">' + escapeHtml(saveMsg) + '</div>';
  }

  function applyAndSave(rebuildPanel) {
    drawTable();
    if (rebuildPanel) renderPanel();
    saveCfg();
  }

  function onEdit(e) {
    const t = e.target;
    if (!t || !t.dataset) return;
    if (t.dataset.hp !== undefined) {
      if (t.value) cfg.headerParams[t.dataset.hp] = t.value; else delete cfg.headerParams[t.dataset.hp];
      applyAndSave(false);
      return;
    }
    if (!t.dataset.rule) return;
    const idx = cfg.rules.findIndex((r) => r.id === t.dataset.rule);
    if (idx < 0) return;
    const rule = cfg.rules[idx];
    const val = t.type === 'checkbox' ? t.checked : t.value;
    if (t.dataset.step !== undefined) {
      rule.steps[Number(t.dataset.step)][t.dataset.field] = val;
      applyAndSave(t.tagName === 'SELECT');
    } else if (t.dataset.field === 'type') {
      if (val === rule.type) return;
      const fresh = defaultRule(val, rule.column);
      fresh.id = rule.id;
      cfg.rules[idx] = fresh;
      applyAndSave(true);
    } else {
      rule[t.dataset.field] = val;
      applyAndSave(t.tagName === 'SELECT' || t.type === 'checkbox');
    }
  }

  function onClick(e) {
    const t = e.target.closest ? e.target.closest('[data-action]') : null;
    if (!t) return;
    const act = t.dataset.action;
    if (act === 'close') { panelEl.hidden = true; return; }
    if (act === 'add-rule') { cfg.rules.push(defaultRule('topbottom')); applyAndSave(true); return; }
    const idx = cfg.rules.findIndex((r) => r.id === t.dataset.rule);
    if (idx < 0) return;
    if (act === 'del-rule') cfg.rules.splice(idx, 1);
    else if (act === 'add-step') cfg.rules[idx].steps.push({ op: '>', v: '', v2: '', color: '#c9ebd8' });
    else if (act === 'del-step') cfg.rules[idx].steps.splice(Number(t.dataset.step), 1);
    applyAndSave(true);
  }

  function buildChrome() {
    const card = document.querySelector('.table-card');
    const bar = document.createElement('div');
    bar.className = 'kpi-toolbar';
    bar.innerHTML = '<button id="kpi-settings-btn" class="kpi-btn">Settings</button>';
    card.parentNode.insertBefore(bar, card);
    panelEl = document.createElement('aside');
    panelEl.className = 'kpi-panel';
    panelEl.hidden = true;
    document.body.appendChild(panelEl);
    document.getElementById('kpi-settings-btn').addEventListener('click', () => {
      panelEl.hidden = !panelEl.hidden;
      if (!panelEl.hidden) renderPanel();
    });
    panelEl.addEventListener('input', onEdit);
    panelEl.addEventListener('change', onEdit);
    panelEl.addEventListener('click', onClick);
  }

  // ---------- Tableau wiring ----------
  async function loadParams(worksheet) {
    try {
      params = await worksheet.getParametersAsync();
      paramsNote = '';
      params.forEach((p) => {
        if (listened[p.name]) return;
        listened[p.name] = true;
        p.addEventListener(tableau.TableauEventType.ParameterChanged, refresh);
      });
    } catch (err) {
      params = [];
      paramsNote = 'Could not read parameters: ' + (err && err.message ? err.message : err);
      console.warn(paramsNote);
    }
  }

  async function refresh() {
    try {
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      await loadParams(worksheet);
      const specFields = await getSpecFields(worksheet);
      const reader = await worksheet.getSummaryDataReaderAsync();
      try {
        renderTable(await reader.getAllPagesAsync(), specFields);
      } finally {
        await reader.releaseAsync();
      }
    } catch (err) {
      console.error(err);
      wrapEl.innerHTML = '<div class="error">Could not read worksheet summary data.\n' +
        escapeHtml(err && err.message ? err.message : err) +
        '\n\nCheck that fields have been assigned to the Data tile and that the extension has permission to access summary data.</div>';
      setStatus('Data error');
    }
  }

  async function start() {
    try {
      buildChrome();
      if (!window.tableau || !tableau.extensions) {
        setStatus('Preview mode');
        return;
      }
      await tableau.extensions.initializeAsync();
      loadCfg();
      setStatus('Connected to Tableau');
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      worksheet.addEventListener(tableau.TableauEventType.SummaryDataChanged, refresh);
      await refresh();
    } catch (err) {
      console.error(err);
      setStatus('Initialization failed');
      wrapEl.innerHTML = '<div class="error">' + escapeHtml(err && err.message ? err.message : err) + '</div>';
    }
  }

  window.addEventListener('load', start);
}());
