'use strict';

const converter = InvoiceConverter;
const byId = id => document.getElementById(id);
const money = new Intl.NumberFormat('en-MY', { minimumFractionDigits: 2, maximumFractionDigits: 2 });
const amount = cents => cents === null ? '—' : money.format(cents / 100);
const integer = new Intl.NumberFormat('en-MY');
const defaultMethods = converter.PAYMENT_DEFAULTS.map(([name, code]) => ({ name, code }));
const state = {
  filename: '', sources: [], selected: 0, result: null, gl: '500-000',
  methods: defaultMethods, template: null, fileRequest: 0, templateRequest: 0
};

function element(tag, text, className) {
  const node = document.createElement(tag);
  if (text != null) node.textContent = text;
  if (className) node.className = className;
  return node;
}

function message(id, text) {
  const node = byId(id);
  node.textContent = text;
  node.hidden = !text;
}

function render() {
  const source = state.sources[state.selected];
  state.result = source ? converter.convert(source, state.methods) : null;
  const result = state.result;
  const invoices = result?.invoices ?? [];
  const hasRows = invoices.length > 0;
  message('export-feedback', '');
  byId('manual-copy').hidden = true;
  byId('clipboard-text').value = '';
  byId('copy').disabled = !hasRows;
  byId('download').disabled = !hasRows;
  byId('clear').hidden = !source;
  byId('drop-title').textContent = source ? state.filename : 'Drag and drop your workbook here';
  byId('drop-description').textContent = source
    ? source.name + ' · Header on row ' + (source.header + 1)
    : 'Excel workbook (.xlsx)';
  byId('browse').textContent = source ? 'Replace workbook' : 'Browse files';
  byId('sheet-field').hidden = state.sources.length < 2;
  byId('sheet-select').replaceChildren(...state.sources.map(({ name }, index) => new Option(name, index)));
  byId('sheet-select').value = String(state.selected);
  byId('invoice-count').textContent = result ? integer.format(invoices.length) : '—';
  byId('invoice-total').textContent = amount(result?.total ?? null);
  byId('source-total').textContent = amount(result?.sourceTotal ?? null);
  byId('methods').replaceChildren(...state.methods.map(({ name }, index) => {
    const row = element('div', null, 'method');
    const entry = result?.paymentTotals[index];
    row.append(element('span', name), element('strong', amount(entry?.cents ?? null)));
    return row;
  }));
  renderBalance(result);
  renderWarnings(result?.warnings ?? []);
  renderPreview(result, hasRows);
}

function renderBalance(result) {
  let text = 'Upload a workbook to check totals.';
  let tone = '';
  if (result) {
    const difference = result.sourceTotal === null ? null : result.total - result.sourceTotal;
    if (difference === null) text = 'Workbook total unavailable.';
    else if (difference === 0) {
      const count = result.mismatchCount;
      text = count
        ? 'Monthly totals match. ' + count + (count === 1 ? ' day has' : ' days have') + ' a discrepancy.'
        : 'Generated invoices match the workbook total.';
    } else {
      text = 'Invoices are RM ' + amount(Math.abs(difference)) + (difference > 0 ? ' above' : ' below') + ' the workbook total.';
    }
    tone = difference === 0 && result.warnings.length === 0 ? 'good' : 'warn';
  }
  const balance = byId('balance');
  balance.dataset.tone = tone;
  balance.querySelector('span').textContent = text;
  balance.querySelector('use').setAttribute('href', tone === 'good' ? '#i-check' : '#i-alert');
}

function renderWarnings(warnings) {
  byId('warnings').hidden = warnings.length === 0;
  byId('warning-title').textContent = 'Reconciliation warnings (' + integer.format(warnings.length) + ')';
  byId('warning-list').replaceChildren(...warnings.map(warning => {
    const item = element('li');
    const description = warning.message ?? (
      'Payments total RM ' + amount(warning.dailyTotal) + ', while Sales shows RM ' + amount(warning.sales) +
      '. Difference RM ' + amount(warning.dailyTotal - warning.sales) + '.'
    );
    item.append(element('strong', warning.title), document.createTextNode(' · ' + description));
    return item;
  }));
}

function renderPreview(result, hasRows) {
  const emptyPreview = byId('empty-preview');
  emptyPreview.hidden = hasRows;
  byId('table-scroll').hidden = !hasRows;
  byId('table-head').replaceChildren();
  byId('table-body').replaceChildren();
  byId('preview-caption').textContent = result
    ? integer.format(result.invoices.length) + ' invoice rows from ' + integer.format(result.days) +
      (result.days === 1 ? ' sales day.' : ' sales days.')
    : 'Generated rows appear here after you upload a workbook.';
  emptyPreview.querySelector('span:last-child').textContent = result
    ? 'This worksheet produced no non-zero payment rows.'
    : 'Upload a workbook or try the sample to preview the export.';
  if (!hasRows) return;

  const headers = state.template?.headers ?? converter.HEADERS;
  byId('preview-caption').textContent += ' SQL Account assigns invoice numbers on import. Scroll sideways to see all ' + headers.length + ' columns.';
  const numeric = headers.map(header => ['_qty', '_unitprice', '_amount'].includes(converter.normalized(header)));
  const moneyColumn = headers.map(header => ['_unitprice', '_amount'].includes(converter.normalized(header)));
  const heading = element('tr');
  headers.forEach((header, index) => {
    const cell = element('th', header, numeric[index] ? 'numeric' : '');
    cell.scope = 'col';
    heading.append(cell);
  });
  byId('table-head').append(heading);

  const limit = 500;
  const rows = converter.exportRows(result.invoices.slice(0, limit), state.gl, headers);
  const batch = document.createDocumentFragment();
  for (const values of rows) {
    const row = element('tr');
    values.forEach((value, index) => {
      row.append(element('td', moneyColumn[index] ? value.toFixed(2) : value, numeric[index] ? 'numeric' : ''));
    });
    batch.append(row);
  }
  byId('table-body').append(batch);
  byId('table-scroll').scrollTo(0, 0);
  if (result.invoices.length > limit) byId('preview-caption').textContent += ' Showing the first ' + limit + ' rows. Exports include every row.';
}

function setWorkbook(workbook, filename) {
  const sources = converter.sources(workbook);
  if (!sources.length) throw new Error('No sales header found. Look for Date, Sales, and at least two recognized payment columns on the same row.');
  state.sources = sources;
  state.filename = filename;
  state.selected = 0;
}

async function readExcel(file) {
  if (!/\.xlsx$/i.test(file.name)) throw new Error('Choose an Excel workbook with an .xlsx extension.');
  const buffer = await file.arrayBuffer();
  const signature = new Uint8Array(buffer, 0, Math.min(4, buffer.byteLength));
  if (signature[0] !== 0x50 || signature[1] !== 0x4B) throw new Error('This file is not a readable .xlsx workbook. Save it as an unencrypted Excel workbook and try again.');
  try {
    return XLSX.read(buffer, { type: 'array', cellDates: false, cellStyles: true, sheetStubs: true });
  } catch {
    throw new Error('Excel could not be read. Check that the workbook opens and is not password-protected.');
  }
}

async function loadSales(file) {
  if (!file) return;
  const request = ++state.fileRequest;
  state.sources = [];
  state.filename = '';
  render();
  message('error', '');
  byId('drop-title').textContent = 'Reading workbook…';
  try {
    const workbook = await readExcel(file);
    if (request !== state.fileRequest) return;
    setWorkbook(workbook, file.name);
  } catch (error) {
    if (request !== state.fileRequest) return;
    message('error', error.message);
  }
  render();
}

function loadSample() {
  state.fileRequest += 1;
  message('error', '');
  const workbook = XLSX.utils.book_new();
  const headers = ['Date', ...defaultMethods.map(method => method.name), 'Sales'];
  const rows = [
    ['Sales & Salary · April 2026'], [], headers,
    ['01/04/2026', 645, 220, 150.50, 300, '-', 45, 55.50, '-', '-', 1416],
    ['02/04/2026', 490, 0, 213.25, 145, 99.90, '-', '-', 40, '-', 988.15],
    ['03/04/2026', 770, 250, 320.75, 200, 65.60, 50, '-', '-', 25, 1681.35],
    ['Total', 1905, 470, 684.50, 645, 165.50, 95, 55.50, 40, 25, 4085.50]
  ];
  XLSX.utils.book_append_sheet(workbook, XLSX.utils.aoa_to_sheet(rows), 'April Sales');
  setWorkbook(workbook, 'Sample Sales & Salary.xlsx');
  render();
}

function addMapping(name, code, fixed = false) {
  const row = element('div', null, fixed ? 'mapping' : 'mapping extra');
  function field(label, value, className, limit, readonly) {
    const wrapper = element('label', label, 'field');
    const input = element('input', null, className);
    input.value = value;
    input.maxLength = limit;
    input.required = true;
    input.readOnly = readonly;
    wrapper.append(input);
    return wrapper;
  }
  row.append(field('Column name', name, 'column-name', 80, fixed), field('Customer code', code, 'customer-code', 10, false));
  if (!fixed) {
    const remove = element('button', 'Remove', 'text-button');
    remove.type = 'button';
    remove.addEventListener('click', () => {
      row.remove();
      byId('add-mapping').focus();
    });
    row.append(remove);
  }
  byId('mapping-fields').append(row);
  return row;
}

function saveSettings(event) {
  event.preventDefault();
  const gl = byId('gl').value.trim();
  const methods = [...byId('mapping-fields').children].map(row => ({
    name: row.querySelector('.column-name').value.trim(),
    code: row.querySelector('.customer-code').value.trim()
  }));
  const names = methods.map(method => converter.headerKey(method.name));
  const feedback = byId('settings-feedback');
  const invalid = !gl || methods.some(method => !method.name || !method.code) ||
    new Set(names).size !== names.length || names.some(name => ['date', 'sales', 'total sales'].includes(name));
  feedback.dataset.error = String(invalid);
  if (invalid) {
    feedback.textContent = 'Enter a GL account and a customer code for each unique payment column. Date and Sales are reserved.';
    return;
  }
  state.gl = gl;
  state.methods = methods;
  render();
  feedback.textContent = 'Settings applied.';
}

function templateStatus(text, error = false) {
  const status = byId('template-status');
  status.textContent = text;
  status.dataset.error = String(error);
  byId('clear-template').hidden = !state.template;
}

async function loadTemplate(file) {
  if (!file) return;
  const request = ++state.templateRequest;
  templateStatus('Reading template…');
  try {
    const workbook = await readExcel(file);
    if (request !== state.templateRequest) return;
    state.template = converter.readTemplate(workbook);
    templateStatus('Using ' + file.name + ' for Excel and clipboard column order.');
    render();
  } catch (error) {
    if (request === state.templateRequest) templateStatus(error.message + (state.template ? ' The previous template is still active.' : ''), true);
  }
}

async function copyRows() {
  const text = converter.clipboard(state.result.invoices, state.gl, state.template);
  const request = state.result;
  if (navigator.clipboard?.writeText) {
    try {
      await navigator.clipboard.writeText(text);
      if (request === state.result) message('export-feedback', 'Copied the header and ' + integer.format(request.invoices.length) + ' invoice rows.');
      return;
    } catch {
      if (request !== state.result) return;
    }
  }
  const box = byId('clipboard-text');
  box.value = text;
  byId('manual-copy').hidden = false;
  box.focus();
  box.select();
  try {
    if (document.execCommand('copy')) {
      byId('manual-copy').hidden = true;
      box.value = '';
      byId('copy').focus();
      message('export-feedback', 'Copied the header and ' + integer.format(request.invoices.length) + ' invoice rows.');
      return;
    }
  } catch {
    // Leave the selection available for the device's copy command.
  }
  message('export-feedback', 'Automatic clipboard access is unavailable. Copy the selected text below.');
}

byId('browse').addEventListener('click', () => byId('upload').click());
byId('upload').addEventListener('change', event => {
  loadSales(event.target.files[0]);
  event.target.value = '';
});
byId('clear').addEventListener('click', () => {
  state.fileRequest += 1;
  state.sources = [];
  state.filename = '';
  message('error', '');
  render();
  byId('browse').focus();
});
byId('sample').addEventListener('click', loadSample);
byId('sheet-select').addEventListener('change', event => {
  state.selected = Number(event.target.value);
  render();
});
const dropzone = byId('dropzone');
dropzone.addEventListener('dragover', event => {
  event.preventDefault();
  event.dataTransfer.dropEffect = 'copy';
  dropzone.classList.add('dragging');
});
dropzone.addEventListener('dragleave', event => {
  if (!dropzone.contains(event.relatedTarget)) dropzone.classList.remove('dragging');
});
dropzone.addEventListener('drop', event => {
  event.preventDefault();
  dropzone.classList.remove('dragging');
  loadSales(event.dataTransfer.files[0]);
});
document.addEventListener('dragover', event => {
  if (event.dataTransfer.types.includes('Files')) event.preventDefault();
});
document.addEventListener('drop', event => {
  if (event.dataTransfer.files.length) event.preventDefault();
});

byId('copy').addEventListener('click', copyRows);
byId('download').addEventListener('click', () => {
  try {
    const workbook = converter.exportWorkbook(state.result.invoices, state.gl, state.template);
    const name = state.filename.replace(/\.xlsx$/i, '');
    XLSX.writeFile(workbook, name + ' - SQL Import.xlsx', { compression: true, cellStyles: true });
    message('export-feedback', 'Excel export generated.');
  } catch {
    message('export-feedback', 'Excel export failed. Try again or use Copy for SQL Account.');
  }
});
defaultMethods.forEach(({ name, code }) => addMapping(name, code, true));
byId('add-mapping').addEventListener('click', () => addMapping('', '').querySelector('input').focus());
byId('settings-form').addEventListener('submit', saveSettings);
byId('choose-template').addEventListener('click', () => byId('template').click());
byId('template').addEventListener('change', event => {
  loadTemplate(event.target.files[0]);
  event.target.value = '';
});
byId('clear-template').addEventListener('click', () => {
  state.templateRequest += 1;
  state.template = null;
  templateStatus('Using the 60-column SQL Account layout.');
  render();
  byId('choose-template').focus();
});

render();
