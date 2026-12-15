'use strict';

// SheetJS CE, vendored from https://cdn.sheetjs.com/xlsx-0.20.3/xlsx-0.20.3.tgz
// Only this short-lived worker reads BIFF. Never reuse the source as a print template.
importScripts('vendor/sheetjs-0.20.3/xlsx.full.min.js');

function convertDial(bytes) {
  const input = XLSX.read(bytes, {
    type: 'array', bookVBA: true, cellHTML: false, cellText: false,
    cellFormula: true, sheetRows: 256
  });
  if (input.vbaraw || input.Workbook?.WBProps?.date1904 ||
      input.SheetNames.some(name => input.Sheets[name]?.['!type'] === 'macro')) {
    throw new Error('unsupported workbook');
  }

  const candidates = input.SheetNames.filter(name => {
    const s = input.Sheets[name];
    return s && (s.D4?.v === '출고시간' || s.E4?.v === '출고시간') &&
      (s.J4?.v === '입고시간' || s.K4?.v === '입고시간');
  });
  if (candidates.length !== 1) throw new Error('ambiguous daily sheet');
  const name = candidates[0], sheet = input.Sheets[name];
  const idColumn = sheet.D4?.v === '출고시간' ? 'C' : 'D';
  if (!Object.keys(sheet).some(ref =>
    /^[CD](?:[5-9]|[12]\d|30)$/.test(ref) && ref[0] === idColumn &&
    /^(?:10[1-9]|11\d|12[0-3])$/.test(String(sheet[ref].v).trim()))) {
    throw new Error('empty daily sheet');
  }
  const range = XLSX.utils.decode_range(sheet['!fullref'] || sheet['!ref']);
  if (range.e.r >= 256 || range.e.c >= 256) throw new Error('oversized sheet');

  // Preserve cached identifiers and simple links for the existing origin checks.
  // Do not copy macros, links to other files, embedded objects or workbook metadata.
  const clean = {'!ref':sheet['!ref'], '!merges':sheet['!merges'] || []};
  for (const [ref, cell] of Object.entries(sheet)) {
    if (ref.startsWith('!') || cell.t === 'z') continue;
    if (!['n', 's', 'b'].includes(cell.t) || cell.v == null) {
      throw new Error('missing or invalid value');
    }
    const value = {t:cell.t, v:cell.v};
    if (cell.f) {
      const formula = cell.f.toUpperCase().replace(/[\s$]/g, '');
      if (!/^(?:[A-Z]{1,2}\d{1,3}|IF\(([A-Z]{1,2}\d{1,3})="","",\1\))$/.test(formula)) {
        throw new Error('unsupported formula');
      }
      value.f = formula;
    }
    clean[ref] = value;
  }
  const book = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(book, clean, name);
  return XLSX.write(book, {type:'array', bookType:'xlsx', bookSST:true});
}

self.onmessage = event => {
  try {
    const result = convertDial(event.data);
    self.postMessage(result, [result]);
  } catch (_) {
    self.postMessage(null);
  }
};
