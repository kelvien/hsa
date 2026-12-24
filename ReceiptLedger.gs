// The first heading in each list is used when a column must be added.
const RECEIPT_COLUMNS = {
  date: ['Date', 'Receipt date', 'Service date'],
  who: ['Who', 'Patient', 'Patient name', 'Family member'],
  description: ['Description', 'Service', 'Service description', 'Procedure', 'For', 'What for', 'Purpose', 'Item', 'Expense description'],
  provider: ['Provider', 'Provider name', 'Vendor', 'Merchant'],
  amount: ['Cost', 'Amount (USD)', 'Amount', 'Amount paid', 'Paid amount', 'Amount paid (USD)', 'Total paid', 'Cost (USD)', 'HSA paid'],
  notes: ['Notes', 'Note', 'Comments'],
  url: ['Receipt link', 'Receipt URL', 'Receipt file', 'Invoice link', 'Attachment link', 'Drive link'],
};

class ReceiptLayoutError extends Error {}

function receiptColumnName_(value) {
  return String(value).toLowerCase().replace(/[^a-z0-9]+/g, ' ').trim();
}

function receiptHeaderPositions_(headers) {
  const names = headers.map(receiptColumnName_);
  return Object.fromEntries(Object.entries(RECEIPT_COLUMNS).map(([field, aliases]) => {
    const normalized = aliases.map(receiptColumnName_);
    return [field, names.flatMap((name, index) => normalized.includes(name) ? [index] : [])];
  }));
}

function readReceiptLayout_(sheet) {
  const lastRow = sheet.getLastRow();
  if (!lastRow) return { headerRow: 1, headers: [], columns: {} };
  const rows = sheet.getRange(1, 1, Math.min(lastRow, 20), sheet.getLastColumn()).getDisplayValues();
  const candidates = rows.flatMap((headers, index) => {
    const positions = receiptHeaderPositions_(headers);
    return positions.description.length && positions.amount.length
      ? [{ headerRow: index + 1, headers, positions }]
      : [];
  });
  if (candidates.length !== 1 || Object.values(candidates[0].positions).some(matches => matches.length > 1)) {
    throw new ReceiptLayoutError(
      `Tab ${sheet.getName()}: expected one header row in rows 1-20 with recognizable description and cost columns and no duplicate matching headers.`
    );
  }
  const { headerRow, headers, positions } = candidates[0];
  const columns = Object.fromEntries(Object.entries(positions)
    .filter(([, indexes]) => indexes.length)
    .map(([field, indexes]) => [field, indexes[0]]));
  return { headerRow, headers, columns };
}

function planReceiptTab_(book, year) {
  const sheet = book.getSheetByName(year);
  if (sheet) return { sheet, layout: readReceiptLayout_(sheet) };
  // New year tabs are copies of the Template tab when the sheet has one.
  const named = book.getSheets().find(tab => tab.getName().trim().toLowerCase() === 'template');
  if (named) return { sheet: null, template: named, copy: true, layout: readReceiptLayout_(named) };
  const yearlyTabs = book.getSheets()
    .filter(tab => /^\d{4}$/.test(tab.getName()) && tab.getLastRow())
    .sort((left, right) => right.getName().localeCompare(left.getName()));
  const template = yearlyTabs.find(tab => tab.getName() < year) || yearlyTabs[0];
  const layout = template ? readReceiptLayout_(template) : { headers: [], columns: {} };
  const headers = layout.headers.slice();
  while (headers.length && !headers[headers.length - 1]) headers.pop();
  return { sheet: null, template, layout: { ...layout, headerRow: 1, headers } };
}

function receiptFileId_(link) {
  return String(link).match(/\/file\/d\/([\w-]+)|[?&]id=([\w-]+)/)?.slice(1).find(Boolean);
}

function openReceiptTab_(book, year) {
  const plan = planReceiptTab_(book, year);
  const isNew = !plan.sheet;
  // New year tabs go second, right after the Template tab.
  const sheet = plan.sheet || (plan.copy
    ? book.insertSheet(year, 1, { template: plan.template })
    : book.insertSheet(year, 1));
  const { headerRow, headers, columns } = plan.layout;
  const additions = [];
  for (const [field, [heading]] of Object.entries(RECEIPT_COLUMNS)) {
    if (columns[field] !== undefined) continue;
    columns[field] = headers.length + additions.length;
    additions.push(heading);
  }
  const lastColumn = headers.length + additions.length;
  if (lastColumn > sheet.getMaxColumns()) {
    const maxColumns = sheet.getMaxColumns();
    sheet.insertColumnsAfter(maxColumns, lastColumn - maxColumns);
  }
  if ((isNew && !plan.copy) || !headers.length) {
    sheet.getRange(headerRow, 1, 1, lastColumn)
      .setValues([[...headers.map(receiptCellText_), ...additions]]);
    sheet.setFrozenRows(headerRow);
  } else if (additions.length) {
    sheet.getRange(headerRow, headers.length + 1, 1, additions.length).setValues([additions]);
  }
  // The who column is plain text, so remove any dropdown, including one copied from the Template tab.
  const rowsBelow = sheet.getMaxRows() - headerRow;
  if (rowsBelow > 0) sheet.getRange(headerRow + 1, columns.who + 1, rowsBelow, 1).clearDataValidations();
  // Receipt links identify rows that were already imported, so retries never add duplicates.
  const count = sheet.getLastRow() - headerRow;
  const imported = new Set(count > 0
    ? sheet.getRange(headerRow + 1, columns.url + 1, count, 1).getValues().flat().map(receiptFileId_).filter(Boolean)
    : []);
  return { sheet, columns, imported, timeZone: book.getSpreadsheetTimeZone() };
}

function appendReceipt_({ sheet, columns, imported, timeZone }, fileId, url, fields) {
  const cells = {
    date: Utilities.parseDate(fields.date, timeZone, 'yyyy-MM-dd'),
    who: receiptCellText_(fields.who),
    description: receiptCellText_(fields.description),
    provider: receiptCellText_(fields.provider),
    amount: fields.amount,
    notes: receiptCellText_(fields.notes),
    url,
  };
  const row = Array(Math.max(...Object.values(columns)) + 1).fill('');
  for (const [field, value] of Object.entries(cells)) row[columns[field]] = value;
  sheet.appendRow(row);
  SpreadsheetApp.flush();
  imported.add(fileId);
}
