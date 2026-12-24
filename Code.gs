const RECEIPT_SUBJECT = 'hsa';
const IMPORTED_LABEL = 'hsa-processed';
// Gmail nests labels with "/". Receipt emails are read from this label, which a Gmail filter applies.
const RECEIPT_LABEL = 'Receipts/HSA';

function setupReceipts() {
  withReceiptLock_(() => {
    const { folderId, sheetId, senders } = receiptSettings_();
    DriveApp.getFolderById(folderId).getName();
    const allowed = receiptSenders_(senders, Gmail.Users.getProfile('me').emailAddress);
    console.info(`Accepting receipt emails from: ${[...allowed].join(', ')}`);
    const receiptLabel = receiptLabelId_(RECEIPT_LABEL, true);
    installReceiptFilter_(allowed, receiptLabel);
    labelExistingReceipts_(allowed, receiptLabel);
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
    const receiptLabel = receiptLabelId_(RECEIPT_LABEL, false);
    if (!receiptLabel) throw new Error(`Gmail label ${RECEIPT_LABEL} doesn't exist. Run setupReceipts to create it and its filter.`);
    const senders = receiptSenders_(senderSetting, Gmail.Users.getProfile('me').emailAddress);
    const query = `${receiptSenderQuery_(senders)} subject:"${RECEIPT_SUBJECT}" -label:${IMPORTED_LABEL}`;
    // Collect candidates before adding labels, which changes the search results.
    const messages = [];
    let pageToken;
    do {
      const page = Gmail.Users.Messages.list('me', { q: query, labelIds: [receiptLabel], maxResults: 100, pageToken });
      for (const { id } of page.messages || []) {
        if (Date.now() >= deadline) break;
        const metadata = Gmail.Users.Messages.get('me', id, {
          format: 'metadata', metadataHeaders: ['Subject', 'From'],
        });
        if (isReceiptMessage_(metadata, senders)) messages.push(id);
        if (messages.length >= 25) break;
      }
      pageToken = page.nextPageToken;
    } while (pageToken && messages.length < 25 && Date.now() < deadline);
    console.info(`Allowed senders: ${[...senders].join(', ')}. Found ${messages.length} new receipt email(s).`);
    if (!messages.length) explainMissingReceipts_(senders, receiptLabel);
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
          Gmail.Users.Messages.modify({ addLabelIds: [labelId] }, 'me', id);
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

// Logs why recent emails with the receipt subject were not picked up by the import search.
function explainMissingReceipts_(senders, receiptLabel) {
  const { messages = [] } = Gmail.Users.Messages.list('me', {
    q: `subject:"${RECEIPT_SUBJECT}" newer_than:30d -label:${IMPORTED_LABEL}`, maxResults: 10,
  });
  if (!messages.length) {
    console.info(`No unprocessed emails with subject "${RECEIPT_SUBJECT}" from the last 30 days were found in this account.`);
    return;
  }
  for (const { id } of messages) {
    const message = Gmail.Users.Messages.get('me', id, { format: 'full' });
    const headers = message.payload.headers || [];
    const subject = receiptHeader_(headers, 'Subject').trim();
    const address = receiptAddress_(receiptHeader_(headers, 'From'));
    const problems = [];
    if (subject.toLowerCase() !== RECEIPT_SUBJECT) problems.push(`subject is "${subject}", not exactly "${RECEIPT_SUBJECT}"`);
    if (!senders.has(address)) problems.push(`sender ${address} is not in RECEIPT_SENDERS`);
    if (!(message.labelIds || []).includes(receiptLabel)) problems.push(`email doesn't have the ${RECEIPT_LABEL} label; run setupReceipts`);
    console.warn(`Skipped email ${id} (${receiptDate_(message)}): ${problems.join('; ') || 'not matched by Gmail search; try resending it'}.`);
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

// The subject must be exactly "hsa" in any letter case, ignoring surrounding spaces, so replies
// ("Re: hsa"), forwards, and longer subjects are never imported.
function isReceiptMessage_(message, senders) {
  const headers = message.payload.headers || [];
  return senders.has(receiptAddress_(receiptHeader_(headers, 'From'))) &&
    receiptHeader_(headers, 'Subject').trim().toLowerCase() === RECEIPT_SUBJECT;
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
  const fields = parseReceiptEmail_(text);
  if (fields.date > receiptDate_(message)) {
    throw new ReceiptInputError('Set date: to the receipt date; it cannot be after the email was sent.');
  }
  const month = fields.date.slice(0, 7);
  const [year, monthNumber] = month.split('-');
  if (!years.has(year)) years.set(year, openReceiptTab_(book, year));
  const tab = years.get(year);
  if (!folders.has(month)) {
    folders.set(month, receiptSubfolder_(receiptSubfolder_(root, year), monthNumber).getId());
  }
  const [part] = parts;
  const key = `${message.id}:${part ? part.partId || 'root' : 'email'}`;
  const file = archiveReceipt_(folders.get(month), key, part
    ? () => Utilities.newBlob(receiptPartBytes_(message.id, part), part.mimeType, receiptFileName_(fields, part.filename))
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
  const name = [fields.date, clean(fields.provider), clean(fields.description)].join('_').slice(0, 180).trim();
  return name + extension;
}

function archiveReceipt_(folderId, key, readBlob) {
  const existing = Drive.Files.list({
    q: `'${folderId}' in parents and trashed = false and appProperties has { key='receiptImportId' and value='${key}' }`,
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

// Keeps one Gmail filter that labels new receipt emails, replacing an older one when the senders change.
// Gmail filters can't require an exact subject, so the importer still checks it.
function installReceiptFilter_(senders, receiptLabel) {
  const criteria = { from: [...senders].join(' OR '), subject: RECEIPT_SUBJECT };
  const filters = Gmail.Users.Settings.Filters.list('me').filter || [];
  const ours = filters.filter(filter => (filter.action?.addLabelIds || []).includes(receiptLabel) &&
    String(filter.criteria?.subject || '').toLowerCase() === RECEIPT_SUBJECT);
  const current = ours.find(filter => filter.criteria.from === criteria.from && !filter.criteria.hasAttachment);
  for (const filter of ours) {
    if (filter !== current) Gmail.Users.Settings.Filters.remove('me', filter.id);
  }
  if (!current) {
    Gmail.Users.Settings.Filters.create({ criteria, action: { addLabelIds: [receiptLabel] } }, 'me');
    console.info(`Created a Gmail filter that labels receipt emails ${RECEIPT_LABEL}.`);
  }
}

// Labels receipt emails that arrived before the filter existed, so they are imported too.
function labelExistingReceipts_(senders, receiptLabel) {
  const query = `${receiptSenderQuery_(senders)} subject:"${RECEIPT_SUBJECT}" -label:${IMPORTED_LABEL}`;
  const { messages = [] } = Gmail.Users.Messages.list('me', { q: query, maxResults: 100 });
  let labeled = 0;
  for (const { id } of messages) {
    const metadata = Gmail.Users.Messages.get('me', id, { format: 'metadata', metadataHeaders: ['Subject', 'From'] });
    if ((metadata.labelIds || []).includes(receiptLabel) || !isReceiptMessage_(metadata, senders)) continue;
    Gmail.Users.Messages.modify({ addLabelIds: [receiptLabel] }, 'me', id);
    labeled++;
  }
  if (labeled) console.info(`Labeled ${labeled} existing receipt email(s) ${RECEIPT_LABEL}.`);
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
