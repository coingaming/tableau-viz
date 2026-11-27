/* global tableau */
(function () {
  'use strict';

  const VERSION = 'v5';
  const DATE_PARTS = ['YEAR', 'QUARTER', 'MONTH', 'WEEK', 'DAY', 'HOUR', 'MINUTE', 'SECOND'];
  let specDebug = '';
  const statusEl = document.getElementById('status');
  const wrapEl = document.getElementById('table-wrap');
  const TEXT_TYPES = ['string', 'bool', 'date', 'date-time'];

  function setStatus(message) {
    statusEl.textContent = message;
  }

  function escapeHtml(value) {
    return String(value == null ? '' : value)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;')
      .replace(/>/g, '&gt;').replace(/"/g, '&quot;')
      .replace(/'/g, '&#039;');
  }

  function cellText(dataValue) {
    if (dataValue == null) return '';
    if (typeof dataValue === 'object' && 'formattedValue' in dataValue) {
      return dataValue.formattedValue == null ? '' : String(dataValue.formattedValue);
    }
    if (typeof dataValue === 'object' && 'value' in dataValue) {
      return dataValue.value == null ? '' : String(dataValue.value);
    }
    return String(dataValue);
  }

  function columnName(c, i) {
    return c.fieldName || c.caption || c.name || ('Field ' + (i + 1));
  }

  // Fields on the "data" encoding, in the order they sit on the Marks card.
  async function getSpecFields(worksheet) {
    try {
      const spec = await worksheet.getVisualSpecificationAsync();
      const marks = spec.marksSpecifications[spec.activeMarksSpecificationIndex];
      specDebug = 'marks=' + spec.marksSpecifications.length + ' idx=' + spec.activeMarksSpecificationIndex +
        ' enc=[' + (marks.encodings || []).map((e) => e.id + ':' + (e.field ? e.field.name : 'nofield')).join(', ') + ']';
      // Fields dropped on the extension's tile report as id 'detail' here, so take every
      // encoding that carries a field, in Marks card order, without duplicates.
      const seen = {};
      return (marks.encodings || [])
        .filter((e) => e.field && !seen[e.field.name] && (seen[e.field.name] = true))
        .map((e) => ({ name: e.field.name, role: e.field.role }));
    } catch (err) {
      console.warn('Could not read visual specification', err);
      specDebug = 'ERR ' + (err && err.message ? err.message : err);
      return [];
    }
  }

  function findSpec(specFields, name) {
    const lower = String(name).toLowerCase();
    const idx = specFields.findIndex((f) => String(f.name).toLowerCase() === lower);
    return idx < 0 ? null : { pos: idx, role: specFields[idx].role };
  }

  function byPos(a, b) {
    return (a.pos - b.pos) || (a.i - b.i);
  }

  // Builds a wide table: dimensions first (in Marks card order), then measures.
  // Handles Measure Names / Measure Values, which Tableau returns as a long table.
  function normalize(columns, rows, specFields) {
    const names = columns.map(columnName);
    const mnIdx = names.findIndex((n) => n.toLowerCase() === 'measure names');
    const mvIdx = names.findIndex((n) => n.toLowerCase() === 'measure values');
    // Marks card position if known; otherwise date parts go coarse to fine (YEAR, QUARTER, MONTH...).
    const pos = (i) => {
      const s = findSpec(specFields, names[i]);
      if (s) return s.pos;
      const m = /^([A-Z]+)\(/i.exec(names[i]);
      const rank = m ? DATE_PARTS.indexOf(m[1].toUpperCase()) : -1;
      return 1e6 + (rank < 0 ? 99 : rank);
    };

    if (mnIdx >= 0 && mvIdx >= 0) {
      const dimIdx = names.map((_, i) => ({ i: i, pos: pos(i) }))
        .filter((o) => o.i !== mnIdx && o.i !== mvIdx)
        .sort(byPos)
        .map((o) => o.i);
      const measureOrder = [];
      const groups = new Map();

      rows.forEach((row) => {
        const dims = dimIdx.map((i) => cellText(row[i]));
        const key = JSON.stringify(dims);
        const measure = cellText(row[mnIdx]);
        if (measureOrder.indexOf(measure) === -1) measureOrder.push(measure);
        let group = groups.get(key);
        if (!group) {
          group = { dims: dims, values: {} };
          groups.set(key, group);
        }
        group.values[measure] = cellText(row[mvIdx]);
      });

      return {
        headers: dimIdx.map((i) => names[i]).concat(measureOrder),
        isMeasure: dimIdx.map(() => false).concat(measureOrder.map(() => true)),
        rows: Array.from(groups.values()).map((g) =>
          g.dims.concat(measureOrder.map((m) => (m in g.values ? g.values[m] : ''))))
      };
    }

    const dims = [];
    const measures = [];
    columns.forEach((c, i) => {
      const s = findSpec(specFields, names[i]);
      const isDim = s && s.role
        ? s.role === 'dimension'
        : TEXT_TYPES.indexOf(c.dataType) >= 0;
      (isDim ? dims : measures).push({ i: i, pos: pos(i) });
    });
    dims.sort(byPos);
    measures.sort(byPos);
    const order = dims.concat(measures).map((o) => o.i);

    return {
      headers: order.map((i) => names[i]),
      isMeasure: order.map((i) => measures.some((m) => m.i === i)),
      rows: rows.map((row) => order.map((i) => cellText(row[i])))
    };
  }

  function renderTable(dataTable, specFields) {
    const columns = dataTable.columns || [];
    const rawRows = dataTable.data || [];

    if (!columns.length) {
      wrapEl.innerHTML = '<div class="empty"><strong>No fields assigned</strong><span>Drag fields onto the Data tile in the Marks card.</span></div>';
      setStatus('Waiting for fields');
      return;
    }

    const table = normalize(columns, rawRows, specFields);

    const headers = table.headers.map((name) => '<th>' + escapeHtml(name) + '</th>').join('');

    const body = table.rows.map((values) => {
      const rowLabel = values.join(' ').toLowerCase();
      const isTotal = /(^|\s)(grand\s+total|total)(\s|$)/i.test(rowLabel);
      const cells = values.map((value, i) => {
        let cls = '';
        if (table.isMeasure[i] && value !== '') {
          const numeric = Number(String(value).replace(/[,\s€$£%]/g, '').replace(/\((.*)\)/, '-$1'));
          if (Number.isFinite(numeric)) {
            if (numeric < 0) cls = 'negative';
            else if (numeric > 0) cls = 'positive';
          }
        }
        return '<td class="' + cls + '">' + escapeHtml(value) + '</td>';
      }).join('');
      return '<tr class="' + (isTotal ? 'total-row' : '') + '">' + cells + '</tr>';
    }).join('');

    wrapEl.innerHTML = '<table><thead><tr>' + headers + '</tr></thead><tbody>' + body + '</tbody></table>';
    // Temporary diagnostic: remove once ordering and colors are confirmed.
    setStatus(VERSION + ' · ' + table.rows.length + ' rows · raw: ' + columns.map(columnName).join(' | ') +
      ' · spec: ' + specDebug);
  }

  async function refresh() {
    try {
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      const specFields = await getSpecFields(worksheet);
      const reader = await worksheet.getSummaryDataReaderAsync();
      try {
        const dataTable = await reader.getAllPagesAsync();
        renderTable(dataTable, specFields);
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
      if (!window.tableau || !tableau.extensions) {
        setStatus('Preview mode');
        return;
      }
      await tableau.extensions.initializeAsync();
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
