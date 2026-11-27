/* global tableau */
(function () {
  'use strict';

  const statusEl = document.getElementById('status');
  const wrapEl = document.getElementById('table-wrap');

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

  // Tableau returns Measure Names / Measure Values as a long table:
  //   Measure Names | Calendar month | Measure Values
  // This turns it back into a wide table: one row per dimension combination,
  // one column per measure. Cell text uses Tableau's formatted values.
  function normalize(columns, rows) {
    const names = columns.map(columnName);
    const mnIdx = names.findIndex((n) => n.toLowerCase() === 'measure names');
    const mvIdx = names.findIndex((n) => n.toLowerCase() === 'measure values');

    if (mnIdx < 0 || mvIdx < 0) {
      return { headers: names, rows: rows.map((row) => row.map(cellText)) };
    }

    const dimIdx = names.map((_, i) => i).filter((i) => i !== mnIdx && i !== mvIdx);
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

    const headers = dimIdx.map((i) => names[i]).concat(measureOrder);
    const wideRows = Array.from(groups.values()).map((g) =>
      g.dims.concat(measureOrder.map((m) => (m in g.values ? g.values[m] : ''))));

    return { headers: headers, rows: wideRows };
  }

  function renderTable(dataTable) {
    const columns = dataTable.columns || [];
    const rawRows = dataTable.data || [];

    if (!columns.length) {
      wrapEl.innerHTML = '<div class="empty"><strong>No fields assigned</strong><span>Drag fields onto the Data tile in the Marks card.</span></div>';
      setStatus('Waiting for fields');
      return;
    }

    console.log('KpiTable v2 columns:', columns.map(columnName));
    const table = normalize(columns, rawRows);

    const headers = table.headers.map((name) => '<th>' + escapeHtml(name) + '</th>').join('');

    const body = table.rows.map((values) => {
      const rowLabel = values.join(' ').toLowerCase();
      const isTotal = /(^|\s)(grand\s+total|total)(\s|$)/i.test(rowLabel);
      const cells = values.map((value, i) => {
        const numeric = Number(String(value).replace(/[,\s€$£%]/g, '').replace(/\((.*)\)/, '-$1'));
        let cls = '';
        if (i > 0 && value !== '' && Number.isFinite(numeric)) {
          if (numeric < 0) cls = 'negative';
          else if (numeric > 0) cls = 'positive';
        }
        return '<td class="' + cls + '">' + escapeHtml(value) + '</td>';
      }).join('');
      return '<tr class="' + (isTotal ? 'total-row' : '') + '">' + cells + '</tr>';
    }).join('');

    wrapEl.innerHTML = '<table><thead><tr>' + headers + '</tr></thead><tbody>' + body + '</tbody></table>';
    setStatus('v2 · ' + table.rows.length + ' rows · ' + table.headers.length + ' columns · raw: ' + columns.map(columnName).join(' | '));
  }

  async function refresh() {
    try {
      const worksheet = tableau.extensions.worksheetContent.worksheet;
      const reader = await worksheet.getSummaryDataReaderAsync();
      try {
        const dataTable = await reader.getAllPagesAsync();
        renderTable(dataTable);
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
