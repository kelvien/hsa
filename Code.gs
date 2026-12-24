const RECEIPT_ADDRESS_TAG = 'hsa';
const IMPORTED_LABEL = 'hsa-processed';

function setupReceipts() {
  withReceiptLock_(() => {
    const { folderId, sheetId, senders } = receiptSettings_();
    DriveApp.getFolderById(folderId).getName();
    const owner = Gmail.Users.getProfile('me').emailAddress;
    const allowed = receiptSenders_(senders, owner);
    const address = receiptInboxAddress_(owner);
    console.info(`Send receipts to ${address}. Accepting them from: ${[...allowed].join(', ')}`);
    installReceiptFilter_(allowed, address, receiptLabelId_(receiptLabelName_(), true));
    const book = SpreadsheetApp.openById(sheetId);
    const year = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy');
    const { sheet, layout, template, copy } = planReceiptTab_(book, year);
    if (!sheet) {
      console.info(`Receipt tab ${year} will be created on the first import${copy
        ? ` as a copy of tab ${template.getName()}`
        : template ? ` with the headers of tab ${template.getName()}` : ''}.`);
      return;
    }
    console.info(`Receipt tab ${year} has recognizable headers on row ${layout.headerRow}.`);
    openReceiptTab_(book, year);
  });
}

function installReceiptTrigger() {
  withReceiptLock_(() => {
    receiptSettings_();
    if (!ScriptApp.getProjectTriggers().some(trigger => trigger.getHandlerFunction() === 'processReceipts')) {
      ScriptApp.newTrigger('processReceipts').timeBased().everyMinutes(15).create();
    }
  });
}

function processReceipts() {
  withReceiptLock_(() => {
    const { folderId, sheetId, senders: senderSetting } = receiptSettings_();
    const deadline = Date.now() + 4 * 60 * 1000;
    const book = SpreadsheetApp.openById(sheetId);
    const root = DriveApp.getFolderById(folderId);
    const labelId = importedLabelId_();
    const receiptLabel = receiptLabelId_(receiptLabelName_(), true);
    const owner = Gmail.Users.getProfile('me').emailAddress;
    const senders = receiptSenders_(senderSetting, owner);
    const address = receiptInboxAddress_(owner);
    const query = `${receiptSenderQuery_(senders)} ${receiptAddressQuery_(address)} -label:${IMPORTED_LABEL}`;
    // Collect candidates before adding labels, which changes the search results.
    const messages = [];
    let pageToken;
    do {
      const page = Gmail.Users.Messages.list('me', { q: query, maxResults: 100, pageToken });
      for (const { id } of page.messages || []) {
        if (Date.now() >= deadline || messages.length >= 25) break;
        const metadata = Gmail.Users.Messages.get('me', id, {
          format: 'metadata', metadataHeaders: ['From', 'To', 'Cc', 'Delivered-To'],
        });
        if (isReceiptMessage_(metadata, senders, address)) messages.push(id);
      }
      pageToken = page.nextPageToken;
    } while (pageToken && messages.length < 25 && Date.now() < deadline);
    console.info(`Allowed senders: ${[...senders].join(', ')}. Found ${messages.length} new receipt email(s).`);
    if (!messages.length) explainMissingReceipts_(senders, address);
    const failures = [];
    let imported = 0;
    const years = new Map();
    const folders = new Map();
    for (const id of messages) {
      if (Date.now() >= deadline) break;
      try {
        const message = Gmail.Users.Messages.get('me', id, { format: 'full' });
        const result = importReceiptMessage_(message, { book, root, years, folders, deadline });
        if (result) {
          Gmail.Users.Messages.modify({ addLabelIds: [labelId, receiptLabel] }, 'me', id);
          imported++;
          console.info(`${result.added ? 'Imported' : 'Already recorded'}: ${result.date} ${result.provider}, tab ${result.year}, ${result.url}`);
        }
      } catch (error) {
        const expected = error instanceof ReceiptLayoutError || error instanceof ReceiptInputError;
        failures.push(error.message);
        console.error(`Email ${id} was not imported and will be retried: ${error.message}`);
        if (!expected) console.error(error.stack);
      }
    }
    console.info(`Done: ${imported} imported, ${failures.length} failed.`);
    if (failures.length) {
      throw new Error(`${failures.length} receipt email(s) failed: ${[...new Set(failures)].join(' | ')}`);
    }
  });
}

// Logs why recent emails sent to the receipt address were not picked up by the import search.
function explainMissingReceipts_(senders, address) {
  const { messages = [] } = Gmail.Users.Messages.list('me', {
    q: `${receiptAddressQuery_(address)} newer_than:30d -label:${IMPORTED_LABEL}`, maxResults: 10,
  });
  if (!messages.length) {
    console.info(`No unprocessed emails sent to ${address} from the last 30 days were found in this account.`);
    return;
  }
  for (const { id } of messages) {
    const message = Gmail.Users.Messages.get('me', id, { format: 'full' });
    const sender = receiptAddress_(receiptHeader_(message.payload.headers || [], 'From'));
    const problem = senders.has(sender)
      ? 'not matched by Gmail search; try resending it'
      : `sender ${sender} is not in RECEIPT_SENDERS`;
    console.warn(`Skipped email ${id} (${receiptDate_(message)}): ${problem}.`);
  }
}

// RECEIPT_SENDERS lists allowed From addresses; when it is unset, only the script owner's address is allowed.
function receiptSenders_(setting, ownAddress) {
  const addresses = (setting || '').split(/[\s,;]+/).filter(Boolean).map(address => address.toLowerCase());
  const invalid = addresses.filter(address => !/^[a-z0-9._%+-]+@[a-z0-9.-]+\.[a-z]{2,}$/.test(address));
  if (invalid.length) {
    throw new Error(`RECEIPT_SENDERS must list plain email addresses separated by commas. Invalid: ${invalid.join(', ')}`);
  }
  return new Set(addresses.length ? addresses : [ownAddress.toLowerCase()]);
}

function receiptSenderQuery_(senders) {
  return `{${[...senders].map(address => `from:${address}`).join(' ')}}`;
}

// Receipts are emails sent to your address with +hsa added, such as you+hsa@gmail.com.
function receiptInboxAddress_(ownAddress) {
  return ownAddress.toLowerCase().replace('@', `+${RECEIPT_ADDRESS_TAG}@`);
}

function receiptAddressQuery_(address) {
  return `{deliveredto:${address} to:${address} cc:${address}}`;
}

// Checks that an allowed sender sent the email to the receipt address; the subject can be anything.
function isReceiptMessage_(message, senders, address) {
  const headers = message.payload.headers || [];
  if (!senders.has(receiptAddress_(receiptHeader_(headers, 'From')))) return false;
  return headers
    .filter(header => ['to', 'cc', 'delivered-to'].includes(header.name.toLowerCase()))
    .some(header => (header.value.toLowerCase().match(/[^\s<>,;"']+@[^\s<>,;"']+/g) || []).includes(address));
}

function receiptAddress_(from) {
  const value = from.trim();
  return (value.match(/<([^<>]+)>$/)?.[1] || value).toLowerCase();
}

function receiptHeader_(headers, name) {
  return headers.find(header => header.name.toLowerCase() === name.toLowerCase())?.value || '';
}

function importReceiptMessage_(message, { book, root, years, folders, deadline }) {
  const text = receiptMessageText_(message);
  // A forwarded email without an attachment is itself the receipt and is saved as a PDF.
  const forwarded = RECEIPT_FORWARD_MARKER.test(text);
  const parts = receiptParts_(message.payload, forwarded);
  if (parts.length > 1 || (!parts.length && !forwarded)) {
    throw new ReceiptInputError('Attach exactly one receipt file or photo, or forward the receipt email.');
  }
  if (Date.now() >= deadline) return false;
  const typed = parseReceiptEmail_(text);
  const sentDate = receiptDate_(message);
  if (typed.date > sentDate) {
    throw new ReceiptInputError('Set date: to the receipt date; it cannot be after the email was sent.');
  }
  const [part] = parts;
  const bytes = part && receiptPartBytes_(message.id, part);
  const fields = completeReceipt_(typed, sentDate,
    () => readReceiptWithAi_(text, part && { mimeType: part.mimeType, bytes }));
  const month = fields.date.slice(0, 7);
  const [year, monthNumber] = month.split('-');
  if (!years.has(year)) years.set(year, openReceiptTab_(book, year));
  const tab = years.get(year);
  if (!folders.has(month)) {
    folders.set(month, receiptSubfolder_(receiptSubfolder_(root, year), monthNumber).getId());
  }
  const key = `${message.id}:${part ? part.partId || 'root' : 'email'}`;
  const file = archiveReceipt_(folders.get(month), key, part
    ? () => Utilities.newBlob(bytes, part.mimeType, receiptFileName_(fields, part.filename))
    : () => receiptEmailPdf_(message, receiptFileName_(fields, 'email.pdf')));
  const url = file.webViewLink || `https://drive.google.com/file/d/${file.id}/view`;
  const summary = { date: fields.date, provider: fields.provider, year, url, added: !tab.imported.has(file.id) };
  if (summary.added) appendReceipt_(tab, file.id, url, fields);
  return summary;
}

function receiptPartBytes_(messageId, part) {
  const body = part.body.attachmentId
    ? Gmail.Users.Messages.Attachments.get('me', messageId, part.body.attachmentId)
    : part.body;
  return receiptDecodeBytes_(body.data);
}

// The Gmail advanced service may return content as a byte array or as unpadded base64url text.
function receiptDecodeBytes_(data) {
  if (typeof data !== 'string') return data;
  const text = data.replace(/\s+/g, '');
  return Utilities.base64DecodeWebSafe(text + '='.repeat((4 - text.length % 4) % 4));
}

function receiptBodies_(message) {
  const bodies = [];
  function collect(part) {
    if (part.filename || /^attachment\b/i.test(receiptHeader_(part.headers || [], 'Content-Disposition').trim())) return;
    if (['text/plain', 'text/html'].includes(part.mimeType) && (part.body?.data || part.body?.attachmentId)) {
      bodies.push(part);
    }
    (part.parts || []).forEach(collect);
  }
  collect(message.payload);
  return bodies;
}

function receiptBodyText_(message, body) {
  const mime = receiptHeader_(body.headers || [], 'Content-Type');
  const charset = mime.match(/\bcharset\s*=\s*"?([\w-]+)/i)?.[1] || 'UTF-8';
  return Utilities.newBlob(receiptPartBytes_(message.id, body)).getDataAsString(charset);
}

function receiptMessageText_(message) {
  const bodies = receiptBodies_(message);
  const body = bodies.find(part => part.mimeType === 'text/plain') || bodies[0];
  if (!body) throw new ReceiptInputError('Include date, who, provider, for, and cost in the body of the email.');
  const text = receiptBodyText_(message, body);
  return body.mimeType === 'text/html' ? receiptHtmlText_(text) : text;
}

// Saves the email itself as a PDF, for forwarded receipts without an attachment.
function receiptEmailPdf_(message, name) {
  const html = receiptBodies_(message).find(part => part.mimeType === 'text/html');
  let page;
  if (html) {
    // Pictures sent inside the email are referenced by Content-ID; embed them so they appear in the PDF.
    const images = new Map();
    (function collect(part) {
      const id = receiptHeader_(part.headers || [], 'Content-ID').trim().replace(/^<|>$/g, '').toLowerCase();
      if (id && /^image\//.test(part.mimeType || '') && (part.body?.data || part.body?.attachmentId)) images.set(id, part);
      (part.parts || []).forEach(collect);
    })(message.payload);
    page = receiptBodyText_(message, html).replace(/(["'])cid:([^"']+)\1/gi, (match, quote, id) => {
      const image = images.get(id.toLowerCase());
      if (!image) return match;
      const data = Utilities.base64Encode(receiptPartBytes_(message.id, image));
      return `${quote}data:${image.mimeType};base64,${data}${quote}`;
    });
  } else {
    const text = receiptMessageText_(message).replace(/[&<>]/g, char => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' })[char]);
    page = `<pre style="white-space: pre-wrap; font-family: sans-serif">${text}</pre>`;
  }
  return Utilities.newBlob(page, 'text/html', 'receipt.html').getAs('application/pdf').setName(name);
}

// Prefers regular attachments; falls back to inline photos and PDFs, which iPhone Mail uses for pictures.
// In a forwarded email, inline pictures belong to the forwarded receipt, so only attachments count.
function receiptParts_(payload, forwarded = false) {
  const files = [];
  (function collect(part) {
    if (part.filename && (part.body?.attachmentId || part.body?.data)) files.push(part);
    (part.parts || []).forEach(collect);
  })(payload);
  const isInline = part => /^inline\b/i.test(receiptHeader_(part.headers || [], 'Content-Disposition').trim());
  const attached = files.filter(part => !isInline(part));
  if (attached.length || forwarded) return attached;
  return files.filter(part => /^(image\/|application\/pdf$)/.test(part.mimeType || ''));
}

// Names the archived file "date_provider_for", keeping the original extension.
function receiptFileName_(fields, originalName) {
  const clean = value => value.replace(/[\\/:*?"<>|\u0000-\u001f]+/g, ' ').replace(/\s+/g, ' ').trim();
  const extension = (originalName || '').match(/\.[A-Za-z0-9]{1,8}$/)?.[0].toLowerCase() || '';
  const name = [fields.date, clean(fields.provider), clean(fields.description)].filter(Boolean).join('_').slice(0, 180).trim();
  return name + extension;
}

// Reuses a file saved by an earlier attempt anywhere in Drive, since Gemini may read a different
// date on a retry and pick another month folder.
function archiveReceipt_(folderId, key, readBlob) {
  const existing = Drive.Files.list({
    q: `trashed = false and appProperties has { key='receiptImportId' and value='${key}' }`,
    fields: 'files(id,webViewLink)', pageSize: 1,
  }).files || [];
  if (existing.length) return existing[0];
  const blob = readBlob();
  return Drive.Files.create({
    name: blob.getName(), parents: [folderId], appProperties: { receiptImportId: key },
  }, blob, { fields: 'id,webViewLink' });
}

function receiptCellText_(value) {
  return value ? "'" + value : '';
}

function receiptDate_(message) {
  return Utilities.formatDate(new Date(Number(message.internalDate)), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

function receiptSubfolder_(parent, name) {
  const matches = parent.getFoldersByName(name);
  return matches.hasNext() ? matches.next() : parent.createFolder(name);
}

// Finds a Gmail label by name, ignoring case. With create, missing parent labels are created too.
function receiptLabelId_(name, create) {
  const labels = Gmail.Users.Labels.list('me').labels || [];
  const find = path => labels.find(label => label.name.toLowerCase() === path.toLowerCase())?.id;
  if (!create) return find(name) || null;
  const parts = name.split('/');
  let id;
  for (let depth = 1; depth <= parts.length; depth++) {
    const path = parts.slice(0, depth).join('/');
    id = find(path) || Gmail.Users.Labels.create({ name: path }, 'me').id;
    if (path.toLowerCase() === name.toLowerCase()) console.info(`Receipt emails are read from Gmail label ${path}.`);
  }
  return id;
}

// Keeps one Gmail filter that labels receipt emails, replacing older ones, including the earlier
// subject-based filter, when the senders or address change.
function installReceiptFilter_(senders, address, receiptLabel) {
  const criteria = { from: [...senders].join(' OR '), query: receiptAddressQuery_(address) };
  const filters = Gmail.Users.Settings.Filters.list('me').filter || [];
  // Only filters this script made: the earlier subject hsa filter, or one for the receipt address.
  const ours = filters.filter(filter => (filter.action?.addLabelIds || []).includes(receiptLabel) && (
    String(filter.criteria?.subject || '').toLowerCase() === 'hsa' ||
    String(filter.criteria?.query || '').includes(`+${RECEIPT_ADDRESS_TAG}@`)));
  const current = ours.find(filter => filter.criteria?.from === criteria.from &&
    filter.criteria?.query === criteria.query && !filter.criteria?.subject && !filter.criteria?.hasAttachment);
  for (const filter of ours) {
    if (filter !== current) Gmail.Users.Settings.Filters.remove('me', filter.id);
  }
  if (!current) {
    Gmail.Users.Settings.Filters.create({ criteria, action: { addLabelIds: [receiptLabel] } }, 'me');
    console.info(`Created a Gmail filter that labels emails sent to ${address} ${receiptLabelName_()}.`);
  }
}

// A Gmail filter and the importer apply this label to receipt emails. Set the RECEIPT_LABEL script
// property to choose it; Gmail nests labels with "/".
function receiptLabelName_() {
  return PropertiesService.getScriptProperties().getProperty('RECEIPT_LABEL') || 'Receipts/HSA';
}

function importedLabelId_() {
  const labels = Gmail.Users.Labels.list('me').labels || [];
  const existing = labels.find(label => label.name.toLowerCase() === IMPORTED_LABEL);
  return existing ? existing.id : Gmail.Users.Labels.create({ name: IMPORTED_LABEL }, 'me').id;
}

function receiptSettings_() {
  const props = PropertiesService.getScriptProperties();
  const folderId = props.getProperty('RECEIPT_FOLDER_ID');
  const sheetId = props.getProperty('RECEIPT_SHEET_ID');
  const senders = props.getProperty('RECEIPT_SENDERS');
  if (!folderId || !sheetId) {
    throw new Error('Set the RECEIPT_FOLDER_ID and RECEIPT_SHEET_ID script properties to your existing destinations.');
  }
  return { folderId, sheetId, senders };
}

function withReceiptLock_(run) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(1000)) throw new Error('Another receipt job is running. Try again after it finishes.');
  try {
    run();
    SpreadsheetApp.flush();
  } finally {
    lock.releaseLock();
  }
}
