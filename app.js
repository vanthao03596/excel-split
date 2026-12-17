'use strict';
const $ = id => document.getElementById(id);
const fmt = n => n.toLocaleString('en-US');
const plural = (n, word) => `${fmt(n)} ${word}${n === 1 ? '' : 's'}`;
const MAX_FILES = 500; // khớp với core.js
const MAX_THUMBS = 24;
const EXAMPLE_ROWS = 23500;

let worker = null;
let base = '';
let sheets = null; // thông tin các sheet của file đang mở
let busy = false;
let urls = [];

const sizeValue = () => {
  const s = $('size').value.replace(/[\s.,]/g, '');
  return /^\d{1,9}$/.test(s) ? Number(s) : 0;
};
const currentSheet = () => (sheets ? sheets[$('sheet').value || 0] : null);

function show(id, text) {
  $(id).textContent = text || '';
  $(id).hidden = !text;
}

function fileSize(bytes) {
  return bytes < 1048576
    ? fmt(Math.max(1, Math.round(bytes / 1024))) + ' KB'
    : (bytes / 1048576).toLocaleString('en-US', { maximumFractionDigits: 1 }) + ' MB';
}

function clearResults() {
  urls.forEach(URL.revokeObjectURL);
  urls = [];
  $('list').replaceChildren();
  $('zip').hidden = true;
  $('results').hidden = true;
}

function render() {
  const size = sizeValue();
  const sheet = currentSheet();
  const total = sheet ? sheet.total : EXAMPLE_ROWS;
  const count = size ? Math.ceil(total / size) : 0;

  for (const b of document.querySelectorAll('.preset')) {
    b.setAttribute('aria-pressed', String(Number(b.dataset.size) === size));
  }

  let problem = '';
  if (!size) problem = 'Enter a whole number of 1 or more.';
  else if (sheet && count > MAX_FILES) {
    problem = `That would make ${fmt(count)} files. Enter at least ${fmt(Math.ceil(total / MAX_FILES))} rows to stay within ${MAX_FILES} files.`;
  }
  show('size-error', problem);
  $('size').setAttribute('aria-invalid', String(!!problem));

  $('plan-label').textContent = sheet ? `${plural(total, 'data row')} will be split into` : `Example: ${plural(total, 'data row')} will be split into`;
  $('plan-count').textContent = size ? plural(count, 'file') : '– files';
  const last = total - (count - 1) * size;
  $('plan-detail').textContent = !count ? (size ? 'This sheet has no data rows below the header.' : '')
    : count === 1 ? `The file has ${plural(total, 'row')} plus the header.`
    : last === size ? `Each file has ${plural(size, 'row')} plus the header.`
    : `Each file has ${plural(size, 'row')} plus the header. The last file has ${plural(last, 'row')}.`;

  const thumbs = [];
  const shown = count > MAX_THUMBS ? MAX_THUMBS - 1 : count;
  for (let i = 0; i < shown; i++) {
    const t = document.createElement('i');
    t.style.setProperty('--fill', i === count - 1 ? last / size : 1);
    thumbs.push(t);
  }
  if (shown < count) {
    const more = document.createElement('b');
    more.textContent = '+' + fmt(count - shown);
    thumbs.push(more);
  }
  $('sheets').replaceChildren(...thumbs);

  const names = sheet ? sheet.header.filter(Boolean) : [];
  show('plan-header', names.length
    ? `Header has ${plural(names.length, 'column')}: ${names.slice(0, 8).map(h => h.slice(0, 60)).join(', ')}${names.length > 8 ? '…' : ''}`
    : '');
  show('plan-warning', sheet && sheet.missing
    ? `${plural(sheet.missing, 'formula cell')} without a saved result will be blank. Open the file in Excel, save it, then choose it again.`
    : '');

  for (const el of document.querySelectorAll('#size, #sheet, .preset')) el.disabled = busy;
  $('go').disabled = busy || !sheet || !count || !!problem;
}

function fail(message) {
  busy = false;
  clearResults();
  if (!sheets) {
    $('drop').classList.remove('loaded');
    $('drop-title').textContent = 'Choose another file or drop it here';
    $('drop-note').textContent = '.xlsx, .xls, .csv';
  }
  show('error', message);
  render();
}

function openFile(file) {
  // Mỗi file dùng một worker mới: hủy việc đang chạy và trả lại bộ nhớ của file cũ.
  if (worker) worker.terminate();
  clearResults();
  sheets = null;
  busy = false;
  base = file.name.replace(/\.[^.]+$/, '') || 'file';
  show('error', '');
  $('sheet-field').hidden = true;
  $('drop').classList.add('loaded');
  $('drop-title').textContent = file.name;
  $('drop-note').textContent = 'Reading file…';
  render();

  const w = worker = new Worker('worker.js');
  w.onmessage = ({ data }) => { if (w === worker) handlers[data.type](data, file); };
  w.onerror = e => {
    e.preventDefault();
    if (w !== worker) return;
    w.terminate();
    worker = null;
    sheets = null;
    fail('Could not process the file. Reload the page and try again.');
  };
  w.postMessage({ type: 'open', file });
}

const handlers = {
  opened(data, file) {
    sheets = data.sheets;
    $('drop-note').textContent = `${fileSize(file.size)}. Click to choose another file`;
    $('sheet').replaceChildren(...sheets.map((s, i) => new Option(`${s.name} (${plural(s.total, 'row')})`, i)));
    $('sheet-field').hidden = sheets.length < 2;
    render();
  },
  file(data) {
    $('progress').max = data.count;
    $('progress').value = data.index + 1;
    $('results-title').textContent = `Splitting: file ${fmt(data.index + 1)} of ${fmt(data.count)}`;

    const li = document.createElement('li');
    const name = document.createElement('strong');
    name.textContent = data.name;
    const info = document.createElement('span');
    info.textContent = `${plural(data.rows, 'row')} (${fmt(data.from)} to ${fmt(data.to)}), ${fileSize(data.blob.size)}`;
    const link = document.createElement('a');
    link.href = URL.createObjectURL(data.blob);
    link.download = data.name;
    link.textContent = 'Download';
    link.setAttribute('aria-label', 'Download ' + data.name);
    urls.push(link.href);
    li.append(name, info, link);
    $('list').append(li);
  },
  done(data) {
    busy = false;
    const url = URL.createObjectURL(data.zip);
    urls.push(url);
    $('zip').onclick = () => {
      const a = document.createElement('a');
      a.href = url;
      a.download = `${base}_split.zip`;
      a.click();
    };
    $('progress').hidden = true;
    $('zip').hidden = false;
    $('results-title').textContent = `Done: ${plural($('list').children.length, 'file')}`;
    render();
    $('results-title').focus();
  },
  error(data) { fail(data.message); },
};

$('file').addEventListener('change', e => {
  const file = e.target.files[0];
  e.target.value = ''; // để chọn lại cùng một file vẫn nhận
  if (file) openFile(file);
});

// Nhận file thả ở bất kỳ đâu, tránh việc trình duyệt tự mở file.
document.addEventListener('dragover', e => { e.preventDefault(); $('drop').classList.add('over'); });
document.addEventListener('dragleave', e => { if (!e.relatedTarget) $('drop').classList.remove('over'); });
document.addEventListener('drop', e => {
  e.preventDefault();
  $('drop').classList.remove('over');
  const file = e.dataTransfer.files[0];
  if (file) openFile(file);
});

// Đổi lựa chọn thì kết quả cũ không còn đúng nữa.
const changed = () => { clearResults(); show('error', ''); render(); };
$('size').addEventListener('input', changed);
$('size').addEventListener('blur', () => { if (sizeValue()) $('size').value = fmt(sizeValue()); });
$('sheet').addEventListener('change', changed);
for (const b of document.querySelectorAll('.preset')) {
  b.addEventListener('click', () => { $('size').value = fmt(Number(b.dataset.size)); changed(); });
}

$('form').addEventListener('submit', e => {
  e.preventDefault();
  if ($('go').disabled) return;
  clearResults();
  show('error', '');
  busy = true;
  $('results').hidden = false;
  $('progress').hidden = false;
  $('progress').removeAttribute('value');
  $('results-title').textContent = 'Splitting…';
  render();
  worker.postMessage({ type: 'split', sheet: Number($('sheet').value || 0), size: sizeValue(), base });
});

render();
