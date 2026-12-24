// The names allowed on the who: line, written to the sheet exactly as spelled here.
const RECEIPT_PEOPLE = ['Alex', 'Sam'];

// Gmail, Apple Mail, and Outlook start forwarded content with one of these lines.
const RECEIPT_FORWARD_MARKER =
  /^[ \t>]*(?:-{2,}[ \t]*(?:forwarded message|original message)[ \t]*-{2,}|begin forwarded message:)/im;

class ReceiptInputError extends Error {}

// Reads fields only from your own text, so lines like "Date:" in a forwarded email are ignored.
function parseReceiptEmail_(text) {
  const marker = text.match(RECEIPT_FORWARD_MARKER);
  const ownText = marker ? text.slice(0, marker.index) : text;
  const fields = new Map();
  for (const line of ownText.split(/\r\n?|\n/)) {
    const match = line.match(/^[ \t]*(date|who|provider|for|cost|notes)[ \t]*:[ \t]*(.*)$/i);
    if (!match) continue;
    const key = match[1].toLowerCase();
    if (fields.has(key)) throw new ReceiptInputError(`Include exactly one ${key}: line.`);
    fields.set(key, match[2].trim());
  }
  const date = parseReceiptDate_(fields.get('date'));
  const who = RECEIPT_PEOPLE.find(name => name.toLowerCase() === fields.get('who')?.toLowerCase());
  if (!who) throw new ReceiptInputError(`Set who: to one of ${RECEIPT_PEOPLE.join(', ')}.`);
  const provider = fields.get('provider');
  if (!provider || provider.length > 200) {
    throw new ReceiptInputError('Set provider: to the provider name, up to 200 characters.');
  }
  const description = fields.get('for');
  if (!description || description.length > 500) {
    throw new ReceiptInputError('Set for: to a one-line description of up to 500 characters.');
  }
  const money = fields.get('cost')?.match(/^\$\s*(\d{1,3}(?:,\d{3})+|\d+)(?:\.(\d{2}))?$/);
  const cents = money ? Number(money[1].replace(/,/g, '') + (money[2] || '00')) : NaN;
  if (!Number.isSafeInteger(cents) || cents <= 0) {
    throw new ReceiptInputError('Set cost: to a positive USD amount such as $45.00.');
  }
  const notes = fields.get('notes') || '';
  if (notes.length > 500) throw new ReceiptInputError('Keep notes: to one line of up to 500 characters.');
  return { date, who, provider, description, amount: cents / 100, notes };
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
