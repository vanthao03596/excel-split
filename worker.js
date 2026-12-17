importScripts('vendor/xlsx.full.min.js', 'vendor/fflate.min.js', 'core.js');

const XLSX_TYPE = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
let book = null;

function splitAll({ sheet, size, base }) {
  // .xlsx vốn đã nén nên ZIP chỉ đóng gói, không nén lại.
  const parts = [];
  const zip = new fflate.Zip((err, chunk) => {
    if (err) throw err;
    parts.push(new Blob([chunk]));
  });
  for (const f of SplitCore.split(book, sheet, size)) {
    const name = `${base}_${f.index + 1}.xlsx`;
    const blob = new Blob([f.bytes], { type: XLSX_TYPE });
    const entry = new fflate.ZipPassThrough(name);
    zip.add(entry);
    entry.push(f.bytes, true);
    postMessage({ type: 'file', name, blob, from: f.from, to: f.to, rows: f.rows, index: f.index, count: f.count });
  }
  zip.end();
  postMessage({ type: 'done', zip: new Blob(parts, { type: 'application/zip' }) });
}

onmessage = async ({ data }) => {
  try {
    if (data.type === 'open') {
      book = SplitCore.parse(new Uint8Array(await data.file.arrayBuffer()));
      postMessage({
        type: 'opened',
        sheets: book.sheets.map(({ name, total, header, missing }) => ({ name, total, header, missing })),
      });
    } else {
      splitAll(data);
    }
  } catch (e) {
    const known = e instanceof SplitCore.UserError;
    if (!known) console.error(e);
    postMessage({
      type: 'error',
      message: known ? e.message : 'Could not process the file. It may be too large for the memory your browser has.',
    });
  }
};
