(function () {
  'use strict';

  const SHEET = 'SLPH_Invoice_Cash_Debit_Credit';
  const HEADERS = [
    'DOCNO(20)', 'DOCNOEX', 'DOCDATE', 'CODE(10)', 'EIV_UTC', 'IRBM_UUID', 'IRBM_LONGID', 'IRBM_STATUS',
    'COMPANYNAME(100)', 'ADDRESS1(60)', 'ADDRESS2(60)', 'ADDRESS3(60)', 'ADDRESS4(60)', 'POSTCODE(10)',
    'CITY(50)', 'STATE(50)', 'COUNTRY(2)', 'PHONE1(200)', 'AGENT(10)', 'TERMS(10)', 'DESCRIPTION(200)',
    'PROJECT(20)', 'CC(200)', 'DOCREF1', 'DOCREF2', 'DOCREF3', 'DOCREF4', 'SALESTAXNO(25)',
    'SERVICETAXNO(25)', 'TIN(14)', 'IDTYPE', 'IDNO(20)', 'TOURISMNO(17)', 'SIC(10)', 'INCOTERMS(3)',
    'SUBMISSIONTYPE', '_SEQ', '_ACCOUNT(10)', '_ITEMCODE(30)', '_DESCRIPTION(200)', '_DESCRIPTION2',
    '_DESCRIPTION3', '_QTY', '_UOM(10)', '_UNITPRICE', '_DISC(20)', '_TAX(10)', '_TAXAMT',
    '_TAXINCLUSIVE', '_AMOUNT', '_IRBM_CLASSIFICATION(3)', '_TAXEXEMPTIONREASON(300)', '_LOCATION(20)',
    '_BATCH(30)', '_PROJECT(20)', '_REMARK1(200)', '_REMARK2(200)', '_FROMDOCTYPE', '_FROMDOCNO', '_FROMSEQNO'
  ];
  const REQUIRED_HEADERS = [
    'DOCNO(20)', 'DOCDATE', 'CODE(10)', 'DESCRIPTION(200)', '_ACCOUNT(10)',
    '_ITEMCODE(30)', '_DESCRIPTION(200)', '_QTY', '_UNITPRICE', '_AMOUNT'
  ];
  const PAYMENT_DEFAULTS = [
    ['Cash', '300-C0002'], ['Bank', '300-B0001'], ['QR', '300-B0001'],
    ['Credit Card', '300-C0001'], ['Atome', '300-A0001'], ['Shopee Pay', '300-S0001'],
    ['Touch ’n Go', '300-B0001'], ['TikTok', '300-B0001'], ['GrabPay', '300-B0001']
  ];
  const normalized = value => String(value ?? '').trim().replace(/\s+/g, ' ').toLowerCase();
  const headerKey = value => normalized(value)
    .replace(/^(bank|credit card) \((?:sdn\.? bhd\.?|ent\.?)\)$/, '$1')
    .replace(/^(?:tng|tngo|touch\s*['‘’]?n\s*go)$/, 'tng')
    .replace(/^(?:(?:m cool|m\s?8) )?tik\s*tok$/, 'tiktok')
    .replace(/^grab\s*pay$/, 'grabpay');
  const empty = value => value == null || String(value).trim() === '';

  function cents(cell) {
    if (cell?.t === 'e' || (cell?.f && empty(cell.v))) return null;
    const value = cell?.v;
    if (empty(value) || /^[-–—]$/.test(String(value).trim())) return 0;
    let number = value;
    if (typeof value === 'string') {
      let input = value.trim().replace(/^\((.*)\)$/, '-$1').replace(/^(\-?)\s*(?:RM|MYR)\s*/i, '$1');
      if (!/^[+-]?(?:(?:\d{1,3}(?:,\d{3})+|\d+)(?:\.\d*)?|\.\d+)$/.test(input)) return null;
      input = input.replaceAll(',', '');
      number = Number(input);
    }
    if (typeof number !== 'number' || !Number.isFinite(number)) return null;
    const amount = Math.abs(number);
    const rounded = Math.round(amount * 100 + Number.EPSILON * amount * 100);
    return Number.isSafeInteger(rounded) ? Math.sign(number) * rounded : null;
  }

  function dateText(value, date1904) {
    let day, month, year;
    if (typeof value === 'number') {
      const parsed = XLSX.SSF.parse_date_code(value, { date1904 });
      if (!parsed) return null;
      ({ d: day, m: month, y: year } = parsed);
    } else if (value instanceof Date) {
      day = value.getUTCDate();
      month = value.getUTCMonth() + 1;
      year = value.getUTCFullYear();
    } else {
      const input = String(value ?? '').trim();
      const iso = input.match(/^(\d{4})[-/.](\d{1,2})[-/.](\d{1,2})(?:[T ]\d{2}:\d{2}(?::\d{2}(?:\.\d+)?)?(?:Z|[+-]\d{2}:?\d{2})?)?$/);
      const local = input.match(/^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/);
      if (iso) [, year, month, day] = iso.map(Number);
      else if (local) {
        [, day, month, year] = local.map(Number);
        if (local[3].length === 2) year += 2000;
      } else return null;
    }
    const check = new Date(Date.UTC(year, month - 1, day));
    if (check.getUTCDate() !== day || check.getUTCMonth() + 1 !== month || check.getUTCFullYear() !== year) return null;
    return [day, month, year].map(part => String(part).padStart(2, '0')).join('/');
  }

  function sparseRows(sheet) {
    const rows = new Map();
    for (const [address, cell] of Object.entries(sheet)) {
      if (address.startsWith('!') || (!cell.f && empty(cell.v))) continue;
      const { r, c } = XLSX.utils.decode_cell(address);
      if (!rows.has(r)) rows.set(r, new Map());
      rows.get(r).set(c, cell);
    }
    return [...rows].sort(([a], [b]) => a - b);
  }

  function sources(workbook) {
    const knownPayments = new Set(PAYMENT_DEFAULTS.map(([name]) => headerKey(name)));
    return workbook.SheetNames.flatMap(name => {
      const rows = sparseRows(workbook.Sheets[name]);
      for (const [index, row] of rows) {
        const columns = new Map();
        for (const [column, cell] of row) {
          const label = headerKey(cell.v);
          if (!columns.has(label)) columns.set(label, []);
          columns.get(label).push(column);
        }
        if (!columns.has('sales') && columns.has('total sales')) columns.set('sales', columns.get('total sales'));
        const matches = [...knownPayments].filter(label => columns.has(label)).length;
        if (columns.get('date')?.length === 1 && columns.get('sales')?.length === 1 && matches >= 2) {
          return [{ name, rows, header: index, columns, date1904: workbook.Workbook?.WBProps?.date1904 ?? false }];
        }
      }
      return [];
    });
  }

  function convert(source, methods) {
    const { rows, header, columns, date1904 } = source;
    const warnings = [];
    const invoices = [];
    const columnFor = name => columns.get(normalized(name))?.[0];
    const paymentTotals = methods.map(({ name }) => ({ name, count: 0, cents: 0 }));
    const standard = new Set(PAYMENT_DEFAULTS.map(([name]) => headerKey(name)));
    const headings = rows.find(([index]) => index === header)[1];
    const duplicatePayments = [];
    const paymentColumns = methods.map(({ name }) => {
      const key = headerKey(name);
      const matches = columns.get(key) ?? [];
      if (!matches.length && !standard.has(key)) {
        warnings.push({ title: name, message: 'Configured payment column is missing from this worksheet.' });
        return [];
      }
      // Distinct TikTok columns are storefronts within one payment category.
      const distinctLabels = new Set(matches.map(column => normalized(headings.get(column).v)));
      if (matches.length > 1 && (key !== 'tiktok' || distinctLabels.size !== matches.length)) {
        duplicatePayments.push({ name, positions: matches, hasAmounts: false });
        return [];
      }
      return matches;
    });
    const dateColumn = columnFor('date');
    const salesColumn = columnFor('sales');
    let sourceTotal = null;
    let foundTotal = false;
    let total = 0;
    let days = 0;
    let mismatchCount = 0;

    for (const [index, row] of rows) {
      if (index <= header) continue;
      const dateCell = row.get(dateColumn);
      const salesCell = row.get(salesColumn);
      if ([...row.values()].some(cell => normalized(cell.v) === 'total')) {
        foundTotal = true;
        if (!empty(salesCell?.v)) sourceTotal = cents(salesCell);
        if (sourceTotal === null) warnings.push({ title: 'Total row', message: 'The Sales total is blank, invalid, or unavailable in the workbook.' });
        break;
      }
      for (const duplicate of duplicatePayments) {
        duplicate.hasAmounts ||= duplicate.positions.some(column => cents(row.get(column)) !== 0);
      }
      const paymentCells = paymentColumns.map(positions => positions.map(column => row.get(column)));
      const hasAmounts = [salesCell, ...paymentCells.flat()].some(cell => cell && cents(cell) !== 0);
      const date = dateText(dateCell?.v, date1904);
      if (!date) {
        if (hasAmounts) warnings.push({ title: 'Excel row ' + (index + 1), message: 'Amounts on this row were skipped because the Date is missing or invalid.' });
        continue;
      }
      days += 1;
      let dailyTotal = 0;
      paymentCells.forEach((cells, methodIndex) => {
        const amounts = cells.map(cents);
        const method = methods[methodIndex];
        if (amounts.includes(null)) {
          warnings.push({ title: date, message: method.name + ' has an invalid amount or an unavailable formula value.' });
        }
        const amount = amounts.reduce((sum, value) => sum + (value ?? 0), 0);
        if (amount === 0) return;
        dailyTotal += amount;
        paymentTotals[methodIndex].count += 1;
        paymentTotals[methodIndex].cents += amount;
        invoices.push({ date, method: method.name, code: method.code, cents: amount });
      });
      total += dailyTotal;
      const sales = cents(salesCell);
      if (sales === null) {
        warnings.push({ title: date, message: 'The Sales amount is invalid or its formula value is unavailable.' });
      } else if (dailyTotal !== sales) {
        mismatchCount += 1;
        warnings.push({ title: date, dailyTotal, sales });
      }
    }
    for (const { name, hasAmounts } of duplicatePayments) {
      if (hasAmounts) {
        warnings.unshift({ title: name, message: 'Payment column appears more than once and contains amounts. Give the columns distinct names in Excel to map each one explicitly.' });
      }
    }
    if (!foundTotal) warnings.push({ title: 'Total row', message: 'No Total row was found. The monthly balance cannot be checked.' });
    return { invoices, paymentTotals, warnings, total, sourceTotal, days, mismatchCount };
  }

  function readTemplate(workbook) {
    const sheet = workbook.Sheets[SHEET];
    if (!sheet) throw new Error('The template must contain a sheet named ' + SHEET + '.');
    const row = sparseRows(sheet).find(([index]) => index === 5)?.[1] ?? new Map();
    const lastColumn = Math.max(-1, ...row.keys());
    const headers = Array.from({ length: lastColumn + 1 }, (_, column) => row.get(column)?.v ?? '');
    for (const header of REQUIRED_HEADERS) {
      if (headers.filter(value => normalized(value) === normalized(header)).length !== 1) {
        throw new Error('Template row 6 must contain exactly one ' + header + ' header.');
      }
    }
    const top = {};
    for (const [address, cell] of Object.entries(sheet)) {
      if (!address.startsWith('!') && XLSX.utils.decode_cell(address).r < 6) top[address] = { ...cell };
    }
    if (sheet['!cols']) top['!cols'] = sheet['!cols'];
    if (sheet['!rows']) top['!rows'] = sheet['!rows'].slice(0, 6);
    if (sheet['!merges']) top['!merges'] = sheet['!merges'].filter(merge => merge.e.r < 6);
    return { headers, top };
  }

  function exportRows(invoices, gl, headers = HEADERS) {
    const keys = headers.map(normalized);
    return invoices.map(({ date, code, cents }, index) => {
      const values = {
        'docno(20)': '<<New>>' + (index + 1),
        docdate: date,
        'code(10)': code,
        'description(200)': 'Sales',
        '_account(10)': gl,
        '_description(200)': 'Sales',
        _qty: 1,
        _unitprice: cents / 100,
        _amount: cents / 100
      };
      return keys.map(key => Object.hasOwn(values, key) ? values[key] : null);
    });
  }

  function exportWorkbook(invoices, gl, template) {
    const headers = template?.headers ?? HEADERS;
    const sheet = { ...template?.top };
    XLSX.utils.sheet_add_aoa(sheet, [headers], { origin: 'A6' });
    XLSX.utils.sheet_add_aoa(sheet, exportRows(invoices, gl, headers), { origin: 'A7' });
    const wide = Object.keys(sheet).filter(key => !key.startsWith('!')).reduce((max, key) => Math.max(max, XLSX.utils.decode_cell(key).c), headers.length - 1);
    sheet['!ref'] = XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: 5 + invoices.length, c: wide } });
    const moneyColumns = headers.flatMap((name, index) => ['_unitprice', '_amount'].includes(normalized(name)) ? [index] : []);
    for (let row = 6; row < 6 + invoices.length; row += 1) {
      for (const column of moneyColumns) sheet[XLSX.utils.encode_cell({ r: row, c: column })].z = '0.00';
    }
    sheet['!cols'] ??= headers.map(name => ({ wch: Math.max(12, name.length + 3) }));
    const workbook = XLSX.utils.book_new();
    XLSX.utils.book_append_sheet(workbook, sheet, SHEET);
    return workbook;
  }

  function clipboard(invoices, gl, template) {
    const headers = template?.headers ?? HEADERS;
    const rows = exportRows(invoices, gl, headers).map(row => row.map((value, column) =>
      ['_unitprice', '_amount'].includes(normalized(headers[column])) ? value.toFixed(2) : value
    ));
    const escape = value => /[\t\r\n"]/.test(String(value ?? '')) ? '"' + String(value).replaceAll('"', '""') + '"' : value;
    return [headers, ...rows].map(row => row.map(escape).join('\t')).join('\r\n');
  }

  globalThis.InvoiceConverter = { SHEET, HEADERS, PAYMENT_DEFAULTS, normalized, headerKey, sources, convert, readTemplate, exportRows, exportWorkbook, clipboard };
})();
