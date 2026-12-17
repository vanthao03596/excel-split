// Chạy: node --test
const test = require('node:test');
const assert = require('node:assert');
const XLSX = require('../vendor/xlsx.full.min.js');
const core = require('../core.js');

const book = (wb, bookType = 'xlsx') => new Uint8Array(XLSX.write(wb, { type: 'array', bookType, cellStyles: true }));
const open = bytes => { const wb = XLSX.read(bytes, { type: 'array', cellNF: true, cellStyles: true }); return { wb, ws: wb.Sheets[wb.SheetNames[0]] }; };
const csv = s => core.parse(new TextEncoder().encode(s));

function sample(rows) {
  const ws = XLSX.utils.aoa_to_sheet([['Mã', 'Ngày', 'Tiền'], ...Array.from({ length: rows }, (_, i) => ['00' + i, 45000 + i, i * 1.5])]);
  for (let r = 2; r <= rows + 1; r++) ws['B' + r].z = 'dd/mm/yyyy';
  ws['!cols'] = [{ wch: 30 }, { wch: 12 }, { wch: 9 }];
  const wb = XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, ws, 'Dữ liệu');
  return wb;
}

for (const type of ['xlsx', 'xls']) {
  test(`${type}: đủ dòng, đúng thứ tự, giữ header và kiểu dữ liệu`, () => {
    const files = [...core.split(core.parse(book(sample(23), type)), 0, 5)];
    assert.deepStrictEqual(files.map(f => f.rows), [5, 5, 5, 5, 3]);
    const codes = [];
    for (const f of files) {
      const { wb, ws } = open(f.bytes);
      assert.strictEqual(wb.SheetNames[0], 'Dữ liệu');
      const rows = XLSX.utils.sheet_to_json(ws, { header: 1 });
      assert.deepStrictEqual(rows[0], ['Mã', 'Ngày', 'Tiền']);
      assert.strictEqual(rows.length, f.rows + 1);
      codes.push(...rows.slice(1).map(r => r[0]));
      assert.strictEqual(ws.A2.t, 's');
      assert.strictEqual(ws.B2.t, 'n');
      assert.strictEqual(ws.B2.z, 'dd/mm/yyyy');
      assert.ok(Math.abs(ws['!cols'][0].wch - 30) <= 1);
    }
    assert.deepStrictEqual(codes, Array.from({ length: 23 }, (_, i) => '00' + i));
  });
}

test('chia hết và ít dòng hơn cỡ chia', () => {
  const b = core.parse(book(sample(10)));
  assert.deepStrictEqual([...core.split(b, 0, 5)].map(f => f.rows), [5, 5]);
  assert.deepStrictEqual([...core.split(b, 0, 1000)].map(f => f.rows), [10]);
});

test('công thức thành giá trị; báo công thức chưa có kết quả', () => {
  const ws = XLSX.utils.aoa_to_sheet([['a', 'b', 'c'], [1, 2, 3]]);
  ws.B2 = { t: 'n', v: 2, f: 'A2*2' };
  ws.C2 = { t: 'n', f: 'A2*3' };
  const b = core.parse(book({ SheetNames: ['S'], Sheets: { S: ws } }));
  assert.strictEqual(b.sheets[0].missing, 1);
  const out = open([...core.split(b, 0, 5)][0].bytes).ws;
  assert.strictEqual(out.B2.v, 2);
  assert.strictEqual(out.B2.f, undefined);
});

test('hệ ngày 1904 được giữ', () => {
  const wb = sample(3);
  wb.Workbook = { WBProps: { date1904: true } };
  const out = open([...core.split(core.parse(book(wb)), 0, 5)][0].bytes);
  assert.ok(out.wb.Workbook.WBProps.date1904);
});

test('bỏ dòng trống đầu/cuối, giữ dòng trống ở giữa', () => {
  const b = csv('\n\nh1,h2\n1,2\n\n3,4\n,\n\n');
  assert.deepStrictEqual(b.sheets[0].header, ['h1', 'h2']);
  assert.strictEqual(b.sheets[0].total, 3);
});

test('csv: tiếng Việt, số 0 đầu, số dài, số lẻ, ngoặc kép', () => {
  const rows = csv('ID;Tên;SĐT;CCCD;Giá\r\n1;"Nguyễn; ""A""\nB";0901234567;1234567890123456789;1.50\r\n').sheets[0].data;
  assert.strictEqual(rows.length, 2);
  assert.deepStrictEqual(rows[1], [
    { t: 'n', v: 1 }, { t: 's', v: 'Nguyễn; "A"\nB' }, { t: 's', v: '0901234567' },
    { t: 's', v: '1234567890123456789' }, { t: 'n', v: 1.5, z: '0.00' },
  ]);
});

test('HTML đặt đuôi .xls', () => {
  const b = csv('<html><meta charset="utf-8"><table><tr><td>Tên</td><td>Mã</td></tr><tr><td>Hà</td><td>007</td></tr></table></html>');
  assert.deepStrictEqual(b.sheets[0].header, ['Tên', 'Mã']);
  assert.strictEqual(b.sheets[0].data[1][1].v, '007');
});

test('lỗi đầu vào có thông báo', () => {
  assert.throws(() => core.parse(new Uint8Array()), core.UserError);
  assert.throws(() => core.parse(new Uint8Array([0x50, 0x4b, 3, 4, 0, 0])), core.UserError);
  assert.throws(() => core.parse(new Uint8Array([0x89, 0x50, 0, 0, 1])), core.UserError);
  assert.throws(() => [...core.split(csv('a,b\n'), 0, 5)], core.UserError);
  assert.throws(() => [...core.split(csv('a\n' + '1\n'.repeat(501)), 0, 1)], core.UserError);
});
