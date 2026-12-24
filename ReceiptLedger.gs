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

// Returns the most recent dropdown rule in a tab's who column, if any. An empty tab is checked on
// the first row below the header, where a copied Template tab keeps its dropdown.
function receiptWhoRule_(sheet, { headerRow, columns }) {
  if (columns.who === undefined) return null;
  const count = Math.max(sheet.getLastRow() - headerRow, 1);
  return sheet.getRange(headerRow + 1, columns.who + 1, count, 1)
    .getDataValidations().flat().filter(Boolean).pop() || null;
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
  // Receipt links identify rows that were already imported, so retries never add duplicates.
  const count = sheet.getLastRow() - headerRow;
  const imported = new Set(count > 0
    ? sheet.getRange(headerRow + 1, columns.url + 1, count, 1).getValues().flat().map(receiptFileId_).filter(Boolean)
    : []);
  // Rows use this tab's who dropdown, else the previous year's, else a Alex/Sam dropdown.
  let whoRule = receiptWhoRule_(sheet, { headerRow, columns });
  let source = `tab ${year}`;
  if (!whoRule && plan.template) {
    whoRule = receiptWhoRule_(plan.template, readReceiptLayout_(plan.template));
    source = `tab ${plan.template.getName()}`;
  }
  if (!whoRule) {
    whoRule = SpreadsheetApp.newDataValidation().requireValueInList(['Alex', 'Sam'], true).build();
    source = 'the default Alex/Sam list';
  }
  const people = receiptDropdownValues_(whoRule);
  console.log(`Using the who dropdown from ${source}: ${[...people.values()].join(', ')}`);
  // Give earlier rows without a dropdown the same one, so every who cell shows it.
  if (count > 0) {
    const range = sheet.getRange(headerRow + 1, columns.who + 1, count, 1);
    const rules = range.getDataValidations();
    const missing = rules.filter(([rule]) => !rule).length;
    if (missing) {
      range.setDataValidations(rules.map(([rule]) => [rule || whoRule]));
      console.log(`Added the who dropdown to ${missing} existing row(s) in tab ${year}.`);
    }
  }
  return { sheet, columns, imported, people, whoRule, timeZone: book.getSpreadsheetTimeZone() };
}

// Maps lowercase names to the exact entries in the who column's dropdown, if it has one.
function receiptDropdownValues_(rule) {
  if (!rule) return new Map();
  const type = rule.getCriteriaType();
  const [source] = rule.getCriteriaValues();
  let values = [];
  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) values = source;
  if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE) values = source.getValues().flat();
  return new Map(values.map(String).filter(Boolean).map(value => [value.trim().toLowerCase(), value]));
}

function receiptPerson_(people, who) {
  return people.get(who) || who.charAt(0).toUpperCase() + who.slice(1);
}

function appendReceipt_({ sheet, columns, imported, people, whoRule, timeZone }, fileId, url, fields) {
  const cells = {
    date: Utilities.parseDate(fields.date, timeZone, 'yyyy-MM-dd'),
    who: receiptPerson_(people, fields.who),
    description: receiptCellText_(fields.description),
    provider: receiptCellText_(fields.provider),
    amount: fields.amount,
    notes: receiptCellText_(fields.notes),
    url,
  };
  const row = Array(Math.max(...Object.values(columns)) + 1).fill('');
  for (const [field, value] of Object.entries(cells)) row[columns[field]] = value;
  sheet.appendRow(row);
  if (whoRule) sheet.getRange(sheet.getLastRow(), columns.who + 1).setDataValidation(whoRule);
  SpreadsheetApp.flush();
  imported.add(fileId);
}
