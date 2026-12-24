const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = ['ReceiptParser.gs', 'ReceiptLedger.gs', 'Code.gs']
  .map(file => fs.readFileSync(path.join(__dirname, '..', file), 'utf8'))
  .join('\n');

function load(globals = {}) {
  return vm.runInNewContext(`${source}\n({
    parseReceiptEmail_, receiptMessageText_, isReceiptMessage_, receiptSenders_, receiptParts_, receiptFileName_, importReceiptMessage_, openReceiptTab_, appendReceipt_,
  });`, {
    SpreadsheetApp: fakeSpreadsheetApp,
    Utilities: { parseDate: date => new Date(`${date}T00:00:00Z`) },
    ...globals,
  });
}

const fakeSpreadsheetApp = {
  flush: () => {},
  newDataValidation: () => ({
    requireValueInList(values) { this.values = values; return this; },
    build() { return dropdown(this.values); },
  }),
  DataValidationCriteria: { VALUE_IN_LIST: 'VALUE_IN_LIST', VALUE_IN_RANGE: 'VALUE_IN_RANGE' },
};

function dropdown(values) {
  return { getCriteriaType: () => 'VALUE_IN_LIST', getCriteriaValues: () => [values] };
}

function fakeBook(tabs, validations = {}) {
  const sheets = new Map(Object.entries(tabs).map(([name, data]) => [name, fakeSheet(name, data, validations[name])]));
  const book = {
    inserted: [],
    getSheetByName: name => sheets.get(name) || null,
    getSheets: () => [...sheets.values()],
    getSpreadsheetTimeZone: () => 'UTC',
    insertSheet: (name, index, { template } = {}) => {
      assert.equal(sheets.has(name), false);
      const sheet = fakeSheet(name, template ? template.data.map(row => [...row]) : []);
      if (template) template.validated.forEach((rule, row) => sheet.validated.set(row, rule));
      sheets.set(name, sheet);
      book.inserted.push({ name, index, template: template?.getName() });
      return sheet;
    },
  };
  return book;
}

// validation applies to existing data rows only, like a dropdown that was set on a fixed range.
function fakeSheet(name, data, validation = null) {
  const validated = new Map(validation ? data.slice(1).map((_, index) => [index + 2, validation]) : []);
  function values(row, column, rows, columns) {
    return Array.from({ length: rows }, (_, r) => Array.from(
      { length: columns }, (_, c) => data[row + r - 1]?.[column + c - 1] ?? ''
    ));
  }
  return {
    data,
    validated,
    getName: () => name,
    getLastRow: () => data.length,
    getLastColumn: () => Math.max(0, ...data.map(row => row.length)),
    getMaxColumns: () => 26,
    setFrozenRows: () => {},
    appendRow: row => data.push([...row]),
    getRange: (row, column, rows, columns) => ({
      getDataValidations: () => Array.from({ length: rows }, (_, r) => [validated.get(row + r) || null]),
      setDataValidation: rule => { assert.equal(column, 2); validated.set(row, rule); },
      setDataValidations: rules => {
        assert.equal(column, 2);
        rules.forEach(([rule], r) => validated.set(row + r, rule));
      },
      getValues: () => values(row, column, rows, columns),
      getDisplayValues: () => values(row, column, rows, columns)
        .map(row => row.map(cell => String(cell).replace(/^'/, ''))),
      setValues: newValues => newValues.forEach((newRow, r) => {
        const target = data[row + r - 1] ||= [];
        newRow.forEach((cell, c) => { target[column + c - 1] = cell; });
      }),
    }),
  };
}

test('reads the receipt date, who, provider, description, cost and optional notes', () => {
  const { parseReceiptEmail_ } = load();
  const result = parseReceiptEmail_(
    'Date: 3/7/2026\r\nWHO: Sam\r\nProvider: Bright Smiles Dental\r\n\r\nFor: Dental exam: follow-up\r\n' +
    'Cost: $1,200.25\r\nNotes: paid with HSA card\r\n'
  );
  assert.equal(result.date, '2026-03-07');
  assert.equal(result.who, 'sam');
  assert.equal(result.provider, 'Bright Smiles Dental');
  assert.equal(result.amount, 1200.25);
  assert.equal(result.description, 'Dental exam: follow-up');
  assert.equal(result.notes, 'paid with HSA card');
  assert.equal(parseReceiptEmail_('date: 2026-12-24\nwho: alex\nprovider: X\nfor: Y\ncost: $1').notes, '');
});

test('rejects missing, duplicate, or ambiguous fields, invalid dates and invalid costs', () => {
  const { parseReceiptEmail_ } = load();
  const valid = { date: '2026-03-07', who: 'sam', provider: 'Clinic', for: 'Exam', cost: '$45' };
  const body = changes => Object.entries({ ...valid, ...changes })
    .filter(([, value]) => value !== undefined).map(([key, value]) => `${key}: ${value}`).join('\n');
  for (const [text, problem] of [
    [body({ date: undefined }), /date:/],
    [body({ date: '2026-02-30' }), /date:/],
    [body({ date: '13/01/2026' }), /date:/],
    [body({ date: 'March 7' }), /date:/],
    [body({ who: 'alex/sam' }), /who:/],
    [body({ provider: undefined }), /provider:/],
    [body({ for: undefined }), /for:/],
    [body({}) + '\nCost: $50', /exactly one cost:/],
    [body({ cost: '$1,2.50' }), /positive USD/],
    [body({ cost: '$0' }), /positive USD/],
    [body({ cost: '-$45' }), /positive USD/],
  ]) {
    assert.throws(() => parseReceiptEmail_(text), problem, text);
  }
});

function emailBody(text, mimeType = 'text/plain') {
  return { mimeType, body: { data: Buffer.from(text).toString('base64url') } };
}

const fakeBodyUtilities = {
  base64DecodeWebSafe: data => {
    if (data.length % 4) throw new Error('Could not decode string.');
    return Buffer.from(data, 'base64url');
  },
  newBlob: bytes => ({ getDataAsString: () => Buffer.from(bytes).toString('utf8') }),
};

test('reads email bodies returned as byte arrays or unpadded base64url text', () => {
  const { parseReceiptEmail_, receiptMessageText_ } = load({ Utilities: fakeBodyUtilities });
  const text = 'date: 2026-03-07\nwho: sam\nprovider: Clinic\nfor: Exam\ncost: $45';
  const unpadded = Buffer.from(text).toString('base64url');
  assert.notEqual(unpadded.length % 4, 0);
  for (const data of [unpadded, [...Buffer.from(text)]]) {
    const message = { payload: { parts: [{ mimeType: 'text/plain', body: { data } }] } };
    assert.equal(parseReceiptEmail_(receiptMessageText_(message)).provider, 'Clinic');
  }
});

test('prefers plain text and supports HTML-only Gmail messages', () => {
  const { parseReceiptEmail_, receiptMessageText_ } = load({ Utilities: fakeBodyUtilities });
  const html = emailBody(
    '<div>date: 2026-01-02</div><div>who: sam</div><div>provider: Eye &amp; Co</div><div>for: Exam &amp; X-rays<br>cost: &#36;45.50</div>' +
    '<blockquote><div>cost: $100.00</div></blockquote>', 'text/html'
  );
  const plain = emailBody('date: 2026-01-02\nwho: alex\nprovider: City Pharmacy\nfor: Checkup\ncost: $23');
  const attachment = { ...plain, filename: 'notes.txt' };
  const htmlResult = parseReceiptEmail_(receiptMessageText_({ payload: { parts: [attachment, html] } }));
  assert.equal(htmlResult.provider, 'Eye & Co');
  assert.equal(htmlResult.description, 'Exam & X-rays');
  assert.equal(htmlResult.amount, 45.5);
  const plainResult = parseReceiptEmail_(receiptMessageText_({ payload: { parts: [attachment, html, plain] } }));
  assert.equal(plainResult.who, 'alex');
  assert.equal(plainResult.amount, 23);
});

test('requires the exact subject, regardless of case, and an allowed sender', () => {
  const { isReceiptMessage_ } = load();
  const allowed = new Set(['me@example.test']);
  const message = (subject, from) => ({ payload: { headers: [
    { name: 'Subject', value: subject }, { name: 'From', value: from },
  ] } });
  for (const subject of ['hsa', 'HSA', 'HsA']) {
    assert.equal(isReceiptMessage_(message(subject, 'Me <ME@example.test>'), allowed), true);
  }
  for (const subject of ['HSA Receipt', 'Re: hsa', 'my hsa']) {
    assert.equal(isReceiptMessage_(message(subject, 'me@example.test'), allowed), false);
  }
  assert.equal(isReceiptMessage_(message('hsa', 'someone@example.test'), allowed), false);
});

test('only accepts the configured senders, defaulting to the script owner', () => {
  const { receiptSenders_, isReceiptMessage_ } = load();
  assert.deepEqual([...receiptSenders_('', 'Owner@Example.test')], ['owner@example.test']);
  const senders = receiptSenders_(' Alex@example.test, sam@example.test;\nother@example.test ', 'owner@example.test');
  assert.deepEqual([...senders], ['alex@example.test', 'sam@example.test', 'other@example.test']);
  const from = address => ({ payload: { headers: [
    { name: 'Subject', value: 'hsa' }, { name: 'From', value: address },
  ] } });
  assert.equal(isReceiptMessage_(from('Sam <SAM@example.test>'), senders), true);
  assert.equal(isReceiptMessage_(from('owner@example.test'), senders), false);
  assert.throws(() => receiptSenders_('sam@example.test, not-an-email', 'owner@example.test'), /Invalid: not-an-email/);
});

test('fills your existing columns in order and recognizes already imported receipts by link', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const prior = ['2026-01-05', 'sam', 'Eye exam', 'Example provider', 35, '', 'https://drive.google.com/file/d/old-file/view'];
  const book = fakeBook({ '2026': [headings, prior] });
  const tab = openReceiptTab_(book, '2026');
  assert.equal(tab.imported.has('old-file'), true);
  appendReceipt_(tab, 'new-file', 'https://drive.google.com/file/d/new-file/view', {
    date: '2026-03-07', who: 'alex', provider: 'Bright Smiles', description: 'Dental exam', amount: 80, notes: 'Cleaning',
  });
  const [headers, existing, inserted] = tab.sheet.data;
  assert.deepEqual(headers, headings);
  assert.deepEqual(existing, prior);
  assert.equal(inserted.length, 7);
  assert.equal(inserted[0].toISOString().slice(0, 10), '2026-03-07');
  assert.deepEqual(inserted.slice(1), [
    'Alex', "'Dental exam", "'Bright Smiles", 80, "'Cleaning", 'https://drive.google.com/file/d/new-file/view',
  ]);
  assert.equal(openReceiptTab_(book, '2026').imported.has('new-file'), true);
});

test('writes the exact dropdown entry for who, regardless of case in the email', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const rule = dropdown(['ALEX', 'Sam']);
  const prior = ['2026-01-02', 'Sam', 'Old', 'Clinic', 5, '', 'https://drive.google.com/file/d/old/view'];
  const book = fakeBook({ '2026': [headings, prior] }, { '2026': rule });
  const tab = openReceiptTab_(book, '2026');
  const fields = who => ({ date: '2026-03-07', who, provider: 'Clinic', description: 'Exam', amount: 1, notes: '' });
  appendReceipt_(tab, 'a', 'link-a', fields('alex'));
  appendReceipt_(tab, 'b', 'link-b', fields('sam'));
  assert.deepEqual(tab.sheet.data.slice(2).map(row => row[1]), ['ALEX', 'Sam']);
  assert.equal(tab.sheet.validated.get(3), rule);
  assert.equal(tab.sheet.validated.get(4), rule);
});

test('adds the who dropdown to earlier rows that lack one', () => {
  const { openReceiptTab_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const rule = dropdown(['Alex', 'Sam']);
  const sheet = fakeSheet('2026', [
    headings,
    ['2026-01-01', 'Sam', 'Old', 'Clinic', 5, '', 'link-1'],
    ['2026-02-01', 'Alex', 'Old', 'Clinic', 5, '', 'link-2'],
  ]);
  sheet.validated.set(3, rule);
  openReceiptTab_({ getSheetByName: () => sheet, getSheets: () => [sheet], getSpreadsheetTimeZone: () => 'UTC' }, '2026');
  assert.equal(sheet.validated.get(2), rule);
  assert.equal(sheet.validated.get(3), rule);
});

test('gives new rows a who dropdown in a new year tab', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const fields = { date: '2027-01-05', who: 'sam', provider: 'Clinic', description: 'Exam', amount: 1, notes: '' };
  const prior = ['2026-12-01', 'Sam', 'Old', 'Clinic', 5, '', 'link'];
  const lastYear = dropdown(['Alex', 'SAM']);

  const fromLastYear = openReceiptTab_(fakeBook({ '2026': [headings, prior] }, { '2026': lastYear }), '2027');
  appendReceipt_(fromLastYear, 'a', 'link-a', fields);
  assert.equal(fromLastYear.sheet.validated.get(2), lastYear);
  assert.equal(fromLastYear.sheet.data[1][1], 'SAM');

  const withoutDropdown = openReceiptTab_(fakeBook({ '2026': [headings, prior] }), '2027');
  appendReceipt_(withoutDropdown, 'b', 'link-b', fields);
  assert.equal(withoutDropdown.sheet.validated.get(2).getCriteriaValues()[0].join(), 'Alex,Sam');
  assert.equal(withoutDropdown.sheet.data[1][1], 'Sam');
});

test('creates a new year tab as the second tab, copied from the Template tab', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const rule = dropdown(['Alex', 'SAM']);
  const book = fakeBook({
    Template: [['HSA receipts'], headings],
    '2026': [headings, ['2026-12-01', 'Sam', 'Old', 'Clinic', 5, '', 'link']],
  });
  book.getSheetByName('Template').validated.set(3, rule);

  const tab = openReceiptTab_(book, '2027');
  appendReceipt_(tab, 'a', 'link-a', {
    date: '2027-01-05', who: 'sam', provider: 'Clinic', description: 'Exam', amount: 1, notes: '',
  });

  assert.equal(JSON.stringify(book.inserted), JSON.stringify([{ name: '2027', index: 1, template: 'Template' }]));
  assert.equal(tab.sheet.data[0][0], 'HSA receipts');
  assert.equal(tab.sheet.data[1].join(), headings.join());
  assert.equal(tab.sheet.data[2][1], 'SAM');
  assert.equal(tab.sheet.validated.get(3), rule);
});

test('creates a new year tab once, using the prior year headings but no prior data', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const book = fakeBook({
    '2025': [['Description', 'Cost']],
    '2026': [headings, ['2026-12-31', 'sam', 'Prior expense', 'Clinic', 45, '', 'link']],
    Summary: [['Existing formulas']],
  });
  const tab = openReceiptTab_(book, '2027');
  assert.deepEqual(tab.sheet.data, [headings.map(heading => `'${heading}`)]);
  appendReceipt_(tab, 'jan', 'receipt-link', {
    date: '2027-01-01', who: 'sam', provider: 'City Pharmacy', description: 'New expense', amount: 65, notes: '',
  });
  assert.equal(openReceiptTab_(book, '2027').sheet, tab.sheet);
  assert.equal(book.getSheetByName('2026').data.length, 2);
  assert.equal(tab.sheet.data[1][0].toISOString().slice(0, 10), '2027-01-01');
  assert.equal(tab.sheet.data[1][4], 65);
});

test('uses your column order for a brand-new spreadsheet', () => {
  const { openReceiptTab_ } = load();
  const tab = openReceiptTab_(fakeBook({}), '2026');
  assert.deepEqual(tab.sheet.data[0], ['Date', 'Who', 'Description', 'Provider', 'Cost', 'Notes', 'Receipt link']);
});

test('leaves an ambiguous existing layout untouched', () => {
  const { openReceiptTab_ } = load();
  const rows = [['Description', 'Amount', 'Cost']];
  const book = fakeBook({ '2026': rows });
  assert.throws(() => openReceiptTab_(book, '2026'), /Tab 2026: expected one header row/);
  assert.deepEqual(rows, [['Description', 'Amount', 'Cost']]);
});

test('files by receipt date, reuses the archive after a failed sheet write, and ignores inline images', () => {
  const archived = new Map();
  const createdFolders = [];
  let writeFails = true;
  const { importReceiptMessage_ } = load({
    Drive: { Files: {
      list: ({ q }) => ({ files: archived.has(q.match(/value='([^']+)'/)[1]) ? [...archived.values()] : [] }),
      create: metadata => {
        assert.deepEqual([...metadata.parents], ['03']);
        const file = { id: 'receipt-file', webViewLink: 'https://drive.google.com/file/d/receipt-file/view' };
        assert.equal(metadata.name, '2026-03-07_=Clinic_=Description.pdf');
        assert.equal(archived.has(metadata.appProperties.receiptImportId), false);
        archived.set(metadata.appProperties.receiptImportId, file);
        return file;
      },
    } },
    Session: { getScriptTimeZone: () => 'America/Chicago' },
    SpreadsheetApp: fakeSpreadsheetApp,
    Utilities: {
      formatDate: date => date.toISOString().slice(0, 10),
      parseDate: date => new Date(`${date}T00:00:00Z`),
      base64DecodeWebSafe: data => Buffer.from(data, 'base64url'),
      newBlob: (bytes, type, name) => ({ getName: () => name, getDataAsString: () => bytes.toString('utf8') }),
    },
  });
  const folder = id => ({
    getId: () => id,
    getFoldersByName: () => ({ hasNext: () => false }),
    createFolder: name => {
      createdFolders.push(`${id}/${name}`);
      return folder(name);
    },
  });
  const book = fakeBook({ '2026': [['Date', 'Who', 'Description', 'Provider', 'Cost', 'Notes', 'Receipt link']] });
  const tab = book.getSheetByName('2026');
  const append = tab.appendRow;
  tab.appendRow = row => {
    if (writeFails) throw new Error('Sheet write failed');
    append(row);
  };
  const part = { partId: '1', filename: '=invoice.pdf', mimeType: 'application/pdf', body: { data: 'eA' } };
  const message = { id: 'email', internalDate: String(Date.UTC(2026, 5, 15)), payload: { parts: [
    emailBody('Date: 2026-03-07\nWho: sam\nProvider: =Clinic\nFor: =Description\nCost: $45.00'),
    part, { ...part, partId: '2', headers: [{ name: 'Content-Disposition', value: 'inline' }] },
  ] } };
  const options = { book, root: folder('root'), years: new Map(), folders: new Map(), deadline: Infinity };
  assert.throws(() => importReceiptMessage_(message, options), /Sheet write failed/);
  writeFails = false;
  assert.equal(importReceiptMessage_(message, options).added, true);
  assert.equal(importReceiptMessage_(message, options).added, false);
  assert.deepEqual(createdFolders, ['root/2026', '2026/03']);
  assert.equal(archived.size, 1);
  const [headers, ...rows] = tab.data;
  assert.equal(rows.length, 1);
  assert.equal(headers.length, 7);
  const row = rows[0];
  assert.equal(row[0].toISOString().slice(0, 10), '2026-03-07');
  assert.deepEqual(row.slice(1), [
    'Sam', "'=Description", "'=Clinic", 45, '', 'https://drive.google.com/file/d/receipt-file/view',
  ]);
});

test('accepts a single inline photo when there is no regular attachment', () => {
  const { receiptParts_ } = load();
  const inline = name => ({
    partId: name, filename: `${name}.jpg`, mimeType: 'image/jpeg', body: { attachmentId: name },
    headers: [{ name: 'Content-Disposition', value: 'inline' }],
  });
  const body = emailBody('date: 2026-03-07');
  assert.equal(receiptParts_({ parts: [body, inline('photo')] }).map(part => part.partId).join(), 'photo');
  const attached = { partId: 'pdf', filename: 'receipt.pdf', mimeType: 'application/pdf', body: { attachmentId: 'pdf' } };
  assert.equal(receiptParts_({ parts: [body, inline('logo'), attached] }).map(part => part.partId).join(), 'pdf');
  assert.equal(receiptParts_({ parts: [body, inline('one'), inline('two')] }).length, 2);
});

test('names the archived file date_provider_for and keeps the extension', () => {
  const { receiptFileName_ } = load();
  const fields = { date: '2026-12-24', provider: 'Bright / Smiles: Dental', description: 'Dental exam?' };
  assert.equal(receiptFileName_(fields, 'IMG_1234.JPG'), '2026-12-24_Bright Smiles Dental_Dental exam.jpg');
  assert.equal(receiptFileName_(fields, 'no-extension'), '2026-12-24_Bright Smiles Dental_Dental exam');
});

test('rejects a receipt date after the email was sent', () => {
  const { importReceiptMessage_ } = load({
    Session: { getScriptTimeZone: () => 'UTC' },
    Utilities: { ...fakeBodyUtilities, formatDate: date => date.toISOString().slice(0, 10) },
  });
  const message = {
    internalDate: String(Date.UTC(2026, 2, 7)),
    payload: { parts: [
      emailBody('date: 2026-03-08\nwho: sam\nprovider: Clinic\nfor: Exam\ncost: $45'),
      { partId: '1', filename: 'receipt.pdf', body: { data: 'eA' } },
    ] },
  };
  assert.throws(() => importReceiptMessage_(message, { deadline: Infinity }), /cannot be after/);
});

test('rejects malformed or multiple-receipt emails before touching Drive or Sheets', () => {
  const { importReceiptMessage_ } = load({ Utilities: fakeBodyUtilities });
  const attachment = { partId: '1', filename: 'receipt.pdf', body: { data: 'eA' } };
  const body = emailBody('date: 2026-03-07\nwho: sam\nprovider: Clinic\nfor: Eye exam\ncost: $45');
  const options = { deadline: Infinity };
  const message = parts => ({ payload: { parts } });
  assert.throws(() => importReceiptMessage_(message([body]), options), /exactly one receipt file or photo/);
  assert.throws(() => importReceiptMessage_(message([body, attachment, { ...attachment, partId: '2' }]), options), /exactly one receipt file or photo/);
  assert.throws(() => importReceiptMessage_(
    message([emailBody('date: 2026-03-07\nwho: sam\nprovider: Clinic\nfor: Eye exam'), attachment]), options
  ), /positive USD/);
});
