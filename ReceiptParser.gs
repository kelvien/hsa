const RECEIPT_FIELD_LINE = /^[ \t]*(date|who|provider|for|cost|notes)[ \t]*:[ \t]*(.*)$/i;

// Gmail, Apple Mail, and Outlook start forwarded content with one of these lines.
const RECEIPT_FORWARD_MARKER =
  /^[ \t>]*(?:-{2,}[ \t]*(?:forwarded message|original message)[ \t]*-{2,}|begin forwarded message:)/im;

class ReceiptInputError extends Error {}

// Your own text is everything above the forwarded part, so lines like "Date:" in a forwarded email
// are ignored.
function receiptOwnText_(text) {
  const marker = text.match(RECEIPT_FORWARD_MARKER);
  return marker ? text.slice(0, marker.index) : text;
}

function receiptFirstLine_(text) {
  return (receiptOwnText_(text).split(/\r\n?|\n/).find(line => line.trim()) || '').trim();
}

// The optional RECEIPT_PEOPLE script property lists names, separated by commas, that are written to
// the sheet spelled as listed, whatever the case in the email. Any other name is written as typed.
function receiptPeople_() {
  return (PropertiesService.getScriptProperties().getProperty('RECEIPT_PEOPLE') || '')
    .split(',').map(name => name.trim()).filter(Boolean);
}

function receiptPerson_(value) {
  return receiptPeople_().find(name => name.toLowerCase() === String(value || '').trim().toLowerCase());
}

// Any name is accepted; known names get the spelling from RECEIPT_PEOPLE.
function receiptWho_(value) {
  const name = String(value || '').replace(/\s+/g, ' ').trim();
  if (!name) return undefined;
  if (name.length > 100) throw new ReceiptInputError('Keep the name on the first line to 100 characters.');
  return receiptPerson_(name) || name;
}

// Reads who from the first line (or a who: line) and any fields you typed. Fields you leave out are
// undefined so Gemini can fill them; typed fields always win, and invalid typed values are rejected.
function parseReceiptEmail_(text) {
  const ownText = receiptOwnText_(text);
  const fields = new Map();
  for (const line of ownText.split(/\r\n?|\n/)) {
    const match = line.match(RECEIPT_FIELD_LINE);
    if (!match) continue;
    const key = match[1].toLowerCase();
    if (fields.has(key)) throw new ReceiptInputError(`Include exactly one ${key}: line.`);
    fields.set(key, match[2].trim());
  }
  const firstLine = receiptFirstLine_(ownText);
  const who = (RECEIPT_FIELD_LINE.test(firstLine) ? undefined : receiptWho_(firstLine)) || receiptWho_(fields.get('who'));
  if (!who) throw new ReceiptInputError('Write who the receipt is for on the first line of the email.');
  const notes = fields.get('notes') || '';
  if (notes.length > 500) throw new ReceiptInputError('Keep notes: to one line of up to 500 characters.');
  const result = { who, notes };
  if (fields.has('date')) result.date = parseReceiptDate_(fields.get('date'));
  if (fields.has('provider')) result.provider = parseReceiptProvider_(fields.get('provider'));
  if (fields.has('for')) result.description = parseReceiptDescription_(fields.get('for'));
  if (fields.has('cost')) result.amount = parseReceiptCost_(fields.get('cost'));
  return result;
}

function parseReceiptProvider_(value) {
  if (!value || value.length > 200) throw new ReceiptInputError('Set provider: to the provider name, up to 200 characters.');
  return value;
}

function parseReceiptDescription_(value) {
  if (!value || value.length > 500) throw new ReceiptInputError('Set for: to a one-line description of up to 500 characters.');
  return value;
}

function parseReceiptCost_(value) {
  const money = value.match(/^\$\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{2}))?$/);
  const cents = money ? Number(money[1].replace(/,/g, '') + (money[2] || '00')) : NaN;
  if (!Number.isSafeInteger(cents) || cents <= 0) {
    throw new ReceiptInputError('Set cost: to a positive USD amount such as $45.00.');
  }
  return cents / 100;
}

function parseReceiptDate_(value) {
  const iso = value?.match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  const us = value?.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  const [year, month, day] = iso ? [iso[1], iso[2], iso[3]] : us ? [us[3], us[1], us[2]] : [];
  const parsed = year && new Date(Date.UTC(year, month - 1, day));
  if (!parsed || parsed.getUTCFullYear() !== Number(year) || parsed.getUTCMonth() !== month - 1 ||
      parsed.getUTCDate() !== Number(day) || year < 2000) {
    throw new ReceiptInputError('Set date: to the receipt date, such as 2026-12-24 or 12/24/2026.');
  }
  return parsed.toISOString().slice(0, 10);
}

function receiptHtmlText_(html) {
  const entities = { amp: '&', lt: '<', gt: '>', quot: '"', apos: "'", nbsp: ' ', dollar: '$' };
  return html
    .replace(/<!--[\s\S]*?-->/g, '')
    .replace(/<(head|script|style|blockquote)\b[^>]*>[\s\S]*?<\/\1\s*>/gi, '')
    .replace(/[\r\n\t]+/g, ' ')
    .replace(/<br\b[^>]*>|<\/(?:div|p|li|tr|section)\s*>/gi, '\n')
    .replace(/<[^>]*>/g, '')
    .replace(/&(#x[0-9a-f]+|#\d+|amp|lt|gt|quot|apos|nbsp|dollar);/gi, (_, entity) => {
      if (entity[0] !== '#') return entities[entity.toLowerCase()];
      const codePoint = /^#x/i.test(entity) ? parseInt(entity.slice(2), 16) : Number(entity.slice(1));
      return codePoint <= 0x10ffff ? String.fromCodePoint(codePoint) : '';
    });
}
