const assert = require('node:assert/strict');
const fs = require('node:fs');
const path = require('node:path');
const test = require('node:test');
const vm = require('node:vm');

const source = ['ReceiptParser.gs', 'ReceiptAi.gs', 'ReceiptLedger.gs', 'Code.gs']
  .map(file => fs.readFileSync(path.join(__dirname, '..', file), 'utf8'))
  .join('\n');

function load(globals = {}) {
  return vm.runInNewContext(`${source}\n({
    parseReceiptEmail_, completeReceipt_, readReceiptWithAi_, receiptMessageText_, isReceiptMessage_, receiptInboxAddress_, receiptSenders_, receiptParts_, receiptFileName_, importReceiptMessage_, openReceiptTab_, appendReceipt_,
  });`, {
    SpreadsheetApp: fakeSpreadsheetApp,
    Utilities: { parseDate: date => new Date(`${date}T00:00:00Z`) },
    PropertiesService: fakeProperties({ RECEIPT_PEOPLE: 'Alex, Sam' }),
    ...globals,
  });
}

function fakeProperties(values) {
  return { getScriptProperties: () => ({ getProperty: name => values[name] ?? null }) };
}

const fakeSpreadsheetApp = {
  flush: () => {},
};

function fakeBook(tabs) {
  const sheets = new Map(Object.entries(tabs).map(([name, data]) => [name, fakeSheet(name, data)]));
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

// validated maps row numbers to the who column's dropdown rule.
function fakeSheet(name, data) {
  const validated = new Map();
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
    getMaxRows: () => 1000,
    setFrozenRows: () => {},
    appendRow: row => data.push([...row]),
    getRange: (row, column, rows, columns) => ({
      clearDataValidations: () => {
        assert.equal(column, 2);
        for (let r = row; r < row + rows; r++) validated.delete(r);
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
  assert.equal(result.who, 'Sam');
  assert.equal(result.provider, 'Bright Smiles Dental');
  assert.equal(result.amount, 1200.25);
  assert.equal(result.description, 'Dental exam: follow-up');
  assert.equal(result.notes, 'paid with HSA card');
  assert.equal(parseReceiptEmail_('date: 2026-12-24\nwho: alex\nprovider: X\nfor: Y\ncost: $1').notes, '');
});

test('reads who from the first line and leaves fields you skip for Gemini', () => {
  const { parseReceiptEmail_ } = load();
  const result = parseReceiptEmail_('\n  SAM \nnotes: from the pharmacy\n\n---------- Forwarded message ---------\nDate: Dec 21\nmeg');
  assert.equal(result.who, 'Sam');
  assert.equal(result.notes, 'from the pharmacy');
  assert.equal([result.date, result.provider, result.description, result.amount].join(), ',,,');
  assert.equal(parseReceiptEmail_('  Grandma   Lee \nreceipt attached').who, 'Grandma Lee');
  assert.equal(parseReceiptEmail_('date: 2026-03-07\nwho: Alex').who, 'Alex');
  assert.throws(() => parseReceiptEmail_('date: 2026-03-07\ncost: $5'), /who the receipt is for on the first line/);
  assert.throws(() => parseReceiptEmail_('x'.repeat(101)), /100 characters/);
});

test('rejects duplicate, ambiguous, or invalid typed fields', () => {
  const { parseReceiptEmail_ } = load();
  const valid = { date: '2026-03-07', who: 'sam', provider: 'Clinic', for: 'Exam', cost: '$45' };
  const body = changes => Object.entries({ ...valid, ...changes })
    .filter(([, value]) => value !== undefined).map(([key, value]) => `${key}: ${value}`).join('\n');
  for (const [text, problem] of [
    [body({ date: '2026-02-30' }), /date:/],
    [body({ date: '13/01/2026' }), /date:/],
    [body({ date: 'March 7' }), /date:/],
    [body({ who: '' }), /first line/],
    [body({ provider: '' }), /provider:/],
    [body({ for: '' }), /for:/],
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
  assert.equal(plainResult.who, 'Alex');
  assert.equal(plainResult.amount, 23);
});

test('accepts emails from an allowed sender to the +hsa address, whatever the subject', () => {
  const { isReceiptMessage_, receiptInboxAddress_ } = load();
  const allowed = new Set(['me@example.test']);
  const address = receiptInboxAddress_('Me@Example.test');
  assert.equal(address, 'me+hsa@example.test');
  const message = (from, recipients) => ({ payload: { headers: [
    { name: 'Subject', value: 'Fwd: Your CVS receipt' }, { name: 'From', value: from }, ...recipients,
  ] } });
  for (const recipients of [
    [{ name: 'To', value: 'Me <ME+HSA@example.test>' }],
    [{ name: 'To', value: 'someone@example.test' }, { name: 'Cc', value: 'x@example.test, me+hsa@example.test' }],
    [{ name: 'Delivered-To', value: 'me@example.test' }, { name: 'Delivered-To', value: 'me+hsa@example.test' }],
  ]) {
    assert.equal(isReceiptMessage_(message('Me <me@example.test>', recipients), allowed, address), true);
  }
  for (const to of ['me@example.test', 'me+hsa2@example.test', 'xme+hsa@example.test']) {
    assert.equal(isReceiptMessage_(message('me@example.test', [{ name: 'To', value: to }]), allowed, address), false);
  }
  const toReceipts = [{ name: 'To', value: address }];
  assert.equal(isReceiptMessage_(message('someone@example.test', toReceipts), allowed, address), false);
});

test('only accepts the configured senders, defaulting to the script owner', () => {
  const { receiptSenders_, isReceiptMessage_ } = load();
  assert.deepEqual([...receiptSenders_('', 'Owner@Example.test')], ['owner@example.test']);
  const senders = receiptSenders_(' Alex@example.test, sam@example.test;\nother@example.test ', 'owner@example.test');
  assert.deepEqual([...senders], ['alex@example.test', 'sam@example.test', 'other@example.test']);
  const from = address => ({ payload: { headers: [
    { name: 'To', value: 'owner+hsa@example.test' }, { name: 'From', value: address },
  ] } });
  assert.equal(isReceiptMessage_(from('Sam <SAM@example.test>'), senders, 'owner+hsa@example.test'), true);
  assert.equal(isReceiptMessage_(from('owner@example.test'), senders, 'owner+hsa@example.test'), false);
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
    date: '2026-03-07', who: 'Alex', provider: 'Bright Smiles', description: 'Dental exam', amount: 80, notes: 'Cleaning',
  });
  const [headers, existing, inserted] = tab.sheet.data;
  assert.deepEqual(headers, headings);
  assert.deepEqual(existing, prior);
  assert.equal(inserted.length, 7);
  assert.equal(inserted[0].toISOString().slice(0, 10), '2026-03-07');
  assert.deepEqual(inserted.slice(1), [
    "'Alex", "'Dental exam", "'Bright Smiles", 80, "'Cleaning", 'https://drive.google.com/file/d/new-file/view',
  ]);
  assert.equal(openReceiptTab_(book, '2026').imported.has('new-file'), true);
});

test('writes who as plain text, spelled as in RECEIPT_PEOPLE whatever the email case', () => {
  const { parseReceiptEmail_, openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const tab = openReceiptTab_(fakeBook({ '2026': [headings] }), '2026');
  for (const [id, who] of [['a', 'ALEX'], ['b', 'sam']]) {
    const fields = parseReceiptEmail_(`date: 2026-03-07
who: ${who}
provider: Clinic
for: Exam
cost: $1`);
    appendReceipt_(tab, id, `link-${id}`, fields);
  }
  assert.equal(tab.sheet.data.slice(1).map(row => row[1]).join(), "'Alex,'Sam");
});

test('creates a new year tab as the second tab, copied from the Template tab', () => {
  const { openReceiptTab_, appendReceipt_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const book = fakeBook({
    Template: [['HSA receipts'], headings],
    '2026': [headings, ['2026-12-01', 'Sam', 'Old', 'Clinic', 5, '', 'link']],
  });
  const tab = openReceiptTab_(book, '2027');
  appendReceipt_(tab, 'a', 'link-a', {
    date: '2027-01-05', who: 'Sam', provider: 'Clinic', description: 'Exam', amount: 1, notes: '',
  });

  assert.equal(JSON.stringify(book.inserted), JSON.stringify([{ name: '2027', index: 1, template: 'Template' }]));
  assert.equal(tab.sheet.data[0][0], 'HSA receipts');
  assert.equal(tab.sheet.data[1].join(), headings.join());
});

test('removes who dropdowns, including ones copied from the Template tab', () => {
  const { openReceiptTab_ } = load();
  const headings = ['date', 'who', 'description', 'provider', 'cost', 'notes', 'receipt link'];
  const rule = { getCriteriaType: () => 'VALUE_IN_LIST' };
  const book = fakeBook({
    Template: [headings],
    '2026': [headings, ['2026-12-01', 'Sam', 'Old', 'Clinic', 5, '', 'link']],
  });
  book.getSheetByName('2026').validated.set(2, rule);
  book.getSheetByName('Template').validated.set(2, rule);
  assert.equal(openReceiptTab_(book, '2026').sheet.validated.size, 0);
  assert.equal(openReceiptTab_(book, '2027').sheet.validated.size, 0);
  assert.equal(book.getSheetByName('Template').validated.size, 1);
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
    Session: { getScriptTimeZone: () => 'UTC' },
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
    "'Sam", "'=Description", "'=Clinic", 45, '', 'https://drive.google.com/file/d/receipt-file/view',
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

test('reads fields only above the forwarded message', () => {
  const { parseReceiptEmail_ } = load();
  const result = parseReceiptEmail_(
    'date: 2026-12-20\nwho: sam\nprovider: CVS\nfor: Prescription\ncost: $12.40\n\n' +
    '---------- Forwarded message ---------\nFrom: CVS <receipts@cvs.test>\nDate: Mon, Dec 21, 2026\ncost: $99.00\n'
  );
  assert.equal(result.date, '2026-12-20');
  assert.equal(result.amount, 12.4);
});

test('saves a forwarded email without an attachment as a PDF, with its pictures', () => {
  let page;
  const created = [];
  const { importReceiptMessage_ } = load({
    Drive: { Files: {
      list: () => ({ files: [] }),
      create: (metadata, blob) => {
        created.push({ name: metadata.name, key: metadata.appProperties.receiptImportId, blob: blob.getName() });
        return { id: 'pdf', webViewLink: 'https://drive.google.com/file/d/pdf/view' };
      },
    } },
    Session: { getScriptTimeZone: () => 'UTC' },
    SpreadsheetApp: fakeSpreadsheetApp,
    Utilities: {
      ...fakeBodyUtilities,
      formatDate: date => date.toISOString().slice(0, 10),
      parseDate: date => new Date(`${date}T00:00:00Z`),
      base64Encode: bytes => Buffer.from(bytes).toString('base64'),
      newBlob: (data, type, name) => ({
        getDataAsString: () => Buffer.from(data).toString('utf8'),
        getAs: as => {
          assert.equal(as, 'application/pdf');
          page = data;
          let pdfName;
          return { setName(value) { pdfName = value; return this; }, getName: () => pdfName };
        },
      }),
    },
  });
  const logo = {
    partId: '2', filename: 'logo.png', mimeType: 'image/png', body: { data: Buffer.from('png').toString('base64url') },
    headers: [{ name: 'Content-Disposition', value: 'inline' }, { name: 'Content-ID', value: '<logo@cvs>' }],
  };
  const message = { id: 'fwd', internalDate: String(Date.UTC(2026, 11, 24)), payload: { parts: [
    emailBody('date: 2026-12-20\nwho: sam\nprovider: CVS\nfor: Prescription\ncost: $12.40\n\n---------- Forwarded message ---------\nDate: Dec 21\nTotal $12.40'),
    emailBody('<div>date: 2026-12-20</div><div>---------- Forwarded message ---------</div><img src="cid:logo@cvs">', 'text/html'),
    logo,
  ] } };
  const folder = id => ({ getId: () => id, getFoldersByName: () => ({ hasNext: () => false }), createFolder: folder });
  const book = fakeBook({ '2026': [['Date', 'Who', 'Description', 'Provider', 'Cost', 'Notes', 'Receipt link']] });
  const result = importReceiptMessage_(message, { book, root: folder('root'), years: new Map(), folders: new Map(), deadline: Infinity });
  assert.equal(result.added, true);
  assert.equal(JSON.stringify(created), JSON.stringify([
    { name: '2026-12-20_CVS_Prescription.pdf', key: 'fwd:email', blob: '2026-12-20_CVS_Prescription.pdf' },
  ]));
  assert.match(page, /<img src="data:image\/png;base64,cG5n">/);
  assert.equal(book.getSheetByName('2026').data[1][4], 12.4);
});

test('fills skipped fields from Gemini, keeps typed fields, and flags what it could not read', () => {
  const { completeReceipt_ } = load();
  const typed = { who: 'Sam', notes: 'paid by card', provider: 'Typed Clinic' };
  const full = completeReceipt_(typed, '2026-12-24', () => ({
    date: '2026-12-20', provider: 'CVS', description: ' Prescription\n refill ', cost: 12.399, confident: true,
  }));
  assert.equal([full.date, full.provider, full.description, full.amount, full.notes].join('|'),
    '2026-12-20|Typed Clinic|Prescription refill|12.4|paid by card');

  const partial = completeReceipt_({ who: 'Sam', notes: '' }, '2026-12-24', () => ({
    date: '2027-01-01', provider: 'CVS', description: null, cost: -5, confident: true,
  }));
  assert.equal([partial.date, partial.provider, partial.description, partial.amount].join('|'), '2026-12-24|CVS||');
  assert.equal(partial.notes, 'Check AI: for, cost, date (used the email date)');

  const unsure = completeReceipt_({ who: 'Sam', notes: '' }, '2026-12-24', () => ({
    date: '2026-12-20', provider: 'CVS', description: 'Exam', cost: 5, confident: false,
  }));
  assert.equal(unsure.notes, 'Check AI: all values');

  const unsurePartial = completeReceipt_({ who: 'Sam', notes: '' }, '2026-12-24', () => ({
    date: '2026-12-20', provider: 'CVS', description: 'Exam', cost: null, confident: false,
  }));
  assert.equal(unsurePartial.notes, 'Check AI: all values, cost');

  let called = false;
  const typedAll = { who: 'Sam', notes: '', date: '2026-12-20', provider: 'A', description: 'B', amount: 1 };
  assert.equal(completeReceipt_(typedAll, '2026-12-24', () => { called = true; }), typedAll);
  assert.equal(called, false);
});

test('sends the receipt file and email text to Gemini on Vertex AI and reads its JSON answer', () => {
  let request;
  const props = { GCP_PROJECT_ID: 'my-project' };
  const { readReceiptWithAi_ } = load({
    PropertiesService: { getScriptProperties: () => ({ getProperty: name => props[name] || null }) },
    ScriptApp: { getOAuthToken: () => 'token' },
    Utilities: { base64Encode: bytes => Buffer.from(bytes).toString('base64') },
    UrlFetchApp: { fetch: (url, options) => {
      request = { url, options };
      return {
        getResponseCode: () => 200,
        getContentText: () => JSON.stringify({ candidates: [{ content: { parts: [{ text: '{"cost": 12.4}' }] } }] }),
      };
    } },
  });
  assert.equal(readReceiptWithAi_('sam', { mimeType: 'application/pdf', bytes: Buffer.from('pdf') }).cost, 12.4);
  assert.equal(request.url, 'https://aiplatform.googleapis.com/v1/projects/my-project/locations/global' +
    '/publishers/google/models/gemini-3.8-flash:generateContent');
  assert.equal(request.options.headers.Authorization, 'Bearer token');
  assert.equal(request.options.headers['x-goog-user-project'], 'my-project');
  const parts = JSON.parse(request.options.payload).contents[0].parts;
  assert.equal(parts[2].inlineData.data, Buffer.from('pdf').toString('base64'));
  readReceiptWithAi_('sam', { mimeType: 'application/zip', bytes: Buffer.from('zip') });
  assert.equal(JSON.parse(request.options.payload).contents[0].parts.length, 2);

  Object.assign(props, { GEMINI_LOCATION: 'us-central1', GEMINI_MODEL: 'gemini-3.7-flash' });
  readReceiptWithAi_('sam');
  assert.equal(request.url, 'https://us-central1-aiplatform.googleapis.com/v1/projects/my-project/locations/us-central1' +
    '/publishers/google/models/gemini-3.7-flash:generateContent');
  delete props.GCP_PROJECT_ID;
  assert.throws(() => readReceiptWithAi_('sam'), /GCP_PROJECT_ID/);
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
  assert.throws(() => importReceiptMessage_(message([body]), options), /exactly one receipt file or photo, or forward/);
  assert.throws(() => importReceiptMessage_(message([body, attachment, { ...attachment, partId: '2' }]), options), /exactly one receipt file or photo/);
  assert.throws(() => importReceiptMessage_(
    message([emailBody('date: 2026-03-07\nwho: sam\nprovider: Clinic\nfor: Eye exam\ncost: $0'), attachment]), options
  ), /positive USD/);
});
