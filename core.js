// Đọc và chia bảng tính. Không đụng tới DOM nên chạy được trong Web Worker lẫn Node (test).
(function (root) {
  const XLSX = root.XLSX || require('./vendor/xlsx.full.min.js');
  const MAX_FILES = 500;

  class UserError extends Error {}

  const hasValue = c => c != null && c.v !== undefined && c.v !== null && c.v !== '';

  // Chỉ đổi text thành số khi không mất gì: "007", "0901..." và dãy quá 15 chữ số vẫn là text.
  function textCell(s) {
    if (s === '') return undefined;
    const m = /^-?(?:0|[1-9]\d*)(?:\.(\d+))?$/.exec(s);
    if (m && s !== '-0' && s.replace(/[-.]/g, '').length <= 15) {
      const cell = { t: 'n', v: Number(s) };
      if (m[1]) cell.z = '0.' + '0'.repeat(m[1].length);
      return cell;
    }
    return { t: 's', v: s };
  }

  function guessDelimiter(text) {
    const count = { ',': 0, ';': 0, '\t': 0, '|': 0 };
    let quoted = false, seen = false;
    for (let i = 0; i < text.length; i++) {
      const ch = text[i];
      if (ch === '"') quoted = !quoted;
      else if (quoted) continue;
      else if (ch === '\n' || ch === '\r') { if (seen) break; }
      else { seen = true; if (ch in count) count[ch]++; }
    }
    return Object.keys(count).reduce((a, b) => (count[b] > count[a] ? b : a));
  }

  function parseCsv(text) {
    let delim;
    const sep = /^sep=(.)\r?\n/i.exec(text);
    if (sep) { delim = sep[1]; text = text.slice(sep[0].length); }
    else delim = guessDelimiter(text);

    const rows = [];
    const n = text.length;
    let row = [], i = 0;
    while (i < n) {
      let val = '', wasQuoted = false;
      if (text[i] === '"') {
        wasQuoted = true;
        i++;
        for (;;) {
          const q = text.indexOf('"', i);
          if (q < 0) { val += text.slice(i); i = n; break; }
          val += text.slice(i, q);
          i = q + 1;
          if (text[i] !== '"') break;
          val += '"';
          i++;
        }
      }
      const start = i;
      while (i < n && text[i] !== delim && text[i] !== '\n' && text[i] !== '\r') i++;
      val += text.slice(start, i);
      row.push(wasQuoted && val !== '' && /^\s|\s$/.test(val) ? { t: 's', v: val } : textCell(val));
      if (i < n && text[i] === delim) {
        i++;
        if (i >= n) row.push(undefined);
        continue;
      }
      if (text[i] === '\r' && text[i + 1] === '\n') i++;
      i++;
      rows.push(row);
      row = [];
    }
    if (row.length) rows.push(row);
    return rows;
  }

  function decodeText(bytes) {
    if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes);
    if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes);
    try {
      return new TextDecoder('utf-8', { fatal: true }).decode(bytes);
    } catch (e) {
      return new TextDecoder('windows-1258').decode(bytes);
    }
  }

  function readBook(data, type, extra) {
    try {
      return XLSX.read(data, Object.assign({
        type, dense: true, cellNF: true, cellText: false, cellHTML: false, cellStyles: true,
      }, extra));
    } catch (e) {
      if (/password|encrypt/i.test(e.message)) {
        throw new UserError('This file is password-protected. Remove the password in Excel, then choose it again.');
      }
      throw new UserError('Could not read this file. It may be damaged, or it is not an Excel or CSV file.');
    }
  }

  function parse(bytes) {
    if (!bytes.length) throw new UserError('This file is empty.');
    const isZip = bytes[0] === 0x50 && bytes[1] === 0x4b;
    const isOle = bytes[0] === 0xd0 && bytes[1] === 0xcf;
    const isBiff = bytes[0] === 0x09 && bytes[1] <= 0x08;

    let wb, convertText = false;
    if (isZip || isOle || isBiff) {
      wb = readBook(bytes, 'array');
    } else {
      const text = decodeText(bytes);
      if (text.includes('\0')) {
        throw new UserError('Could not read this file. Choose an .xlsx, .xls or .csv file.');
      }
      // Nhiều phần mềm xuất HTML hoặc XML nhưng đặt đuôi .xls
      if (/^\s*</.test(text)) {
        convertText = !text.includes('urn:schemas-microsoft-com:office:spreadsheet');
        wb = readBook(text, 'string', { raw: true });
      } else {
        return { date1904: false, sheets: [describe('Sheet1', parseCsv(text))] };
      }
    }

    const sheets = [];
    for (const name of wb.SheetNames) {
      const ws = wb.Sheets[name];
      if (!ws || !ws['!data']) continue;
      if (convertText) {
        for (const row of ws['!data']) {
          if (row) row.forEach((c, i) => { if (c && c.t === 's') row[i] = textCell(c.v); });
        }
      }
      sheets.push(describe(name, ws['!data'], ws['!cols']));
    }
    if (!sheets.length) throw new UserError('This file has no data sheets.');
    const props = wb.Workbook && wb.Workbook.WBProps;
    return { date1904: !!(props && props.date1904), sheets };
  }

  // Header là dòng đầu tiên có dữ liệu; dòng trống ở cuối (chỉ có định dạng) bị bỏ.
  function describe(name, data, cols) {
    let first = -1, last = -1, width = 0, missing = 0;
    for (let r = 0; r < data.length; r++) {
      const row = data[r];
      if (!row) continue;
      let filled = false;
      for (let c = 0; c < row.length; c++) {
        const cell = row[c];
        if (!cell) continue;
        if (hasValue(cell)) {
          filled = true;
          if (c >= width) width = c + 1;
        } else if (cell.f) {
          missing++;
          filled = true;
        }
      }
      if (filled) { if (first < 0) first = r; last = r; }
    }
    const header = [];
    if (first >= 0) {
      for (let c = 0; c < width; c++) {
        const cell = data[first][c];
        header.push(hasValue(cell) ? String(cell.v) : '');
      }
    }
    return { name, data, cols, first, width, header, missing, total: first < 0 ? 0 : last - first };
  }

  function cleanRow(row, width) {
    const out = [];
    if (!row) return out;
    for (let c = 0; c < width; c++) {
      const cell = row[c];
      if (!hasValue(cell)) continue;
      const copy = { t: cell.t, v: cell.v };
      if (cell.z) copy.z = cell.z;
      if (cell.w && cell.t === 'e') copy.w = cell.w;
      if (cell.l) copy.l = cell.l;
      out[c] = copy;
    }
    return out;
  }

  // Trả lần lượt từng file { index, count, from, to, rows, bytes }; from/to tính theo dòng dữ liệu, từ 1.
  function* split(book, sheetIndex, size) {
    const sheet = book.sheets[sheetIndex];
    if (!Number.isSafeInteger(size) || size < 1) throw new UserError('Rows per file must be a whole number of 1 or more.');
    if (!sheet.total) throw new UserError('This sheet has no data rows below the header.');
    const count = Math.ceil(sheet.total / size);
    if (count > MAX_FILES) throw new UserError('That would make more than ' + MAX_FILES + ' files.');

    for (let i = 0; i < count; i++) {
      const from = i * size + 1;
      const to = Math.min(from + size - 1, sheet.total);
      const data = [cleanRow(sheet.data[sheet.first], sheet.width)];
      for (let r = from; r <= to; r++) data.push(cleanRow(sheet.data[sheet.first + r], sheet.width));

      const ws = {
        '!data': data,
        '!ref': XLSX.utils.encode_range({ s: { r: 0, c: 0 }, e: { r: data.length - 1, c: sheet.width - 1 } }),
      };
      if (sheet.cols) ws['!cols'] = sheet.cols.slice(0, sheet.width);
      const wb = { SheetNames: [sheet.name], Sheets: { [sheet.name]: ws } };
      if (book.date1904) wb.Workbook = { WBProps: { date1904: true } };

      let bytes;
      try {
        bytes = new Uint8Array(XLSX.write(wb, { type: 'array', bookType: 'xlsx', compression: true, bookSST: true }));
      } catch (e) {
        if (/32767/.test(e.message)) throw new UserError('A cell is longer than 32,767 characters, which is over the Excel limit.');
        throw e;
      }
      yield { index: i, count, from, to, rows: to - from + 1, bytes };
    }
  }

  const api = { parse, split, parseCsv, UserError, MAX_FILES };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  else root.SplitCore = api;
})(typeof self !== 'undefined' ? self : globalThis);
