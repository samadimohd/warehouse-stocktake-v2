const { test } = require('node:test');
const assert = require('node:assert');
const core = require('../core.js');
const xlsx = require('../xlsx.js');

test('clean strips control chars and converts Arabic digits', () => {
  assert.equal(core.clean('  كود\u0001 ١٢٣  '), 'كود 123');
  assert.equal(core.clean('a'.repeat(300), 200).length, 200);
});

test('fold + Arabic forgiving search (hamza, teh marbuta, maksura)', () => {
  assert.equal(core.fold('إبرة'), core.fold('ابره'));
  assert.equal(core.fold('مدرسة'), core.fold('مدرسه'));
  assert.ok(core.matchesQuery({ code: 'A1', name: 'أنبوب معدني', location: 'رف ٣' }, 'انبوب'));
  assert.ok(core.matchesQuery({ code: 'A1', name: 'x', location: 'رف 3' }, 'رف ٣'));
  assert.ok(!core.matchesQuery({ code: 'A1', name: 'x' }, 'غير موجود'));
});

test('parseCodeName splits code - name', () => {
  assert.deepEqual(core.parseCodeName('12345 - مسمار'), { code: '12345', name: 'مسمار' });
  assert.deepEqual(core.parseCodeName('ABC-9'), { code: 'ABC-9', name: '' });
});

test('findInCatalog: exact match before leading-zero stripping', () => {
  const catalog = [{ code: '001', name: 'first' }, { code: '01', name: 'second' }, { code: '1', name: 'third' }];
  assert.equal(core.findInCatalog(catalog, '01').name, 'second');
  assert.equal(core.findInCatalog(catalog, '0001').name, 'first'); // stripped fallback
  assert.equal(core.findInCatalog(catalog, '999'), null);
});

test('duplicate detection', () => {
  assert.deepEqual(core.findDuplicates([{ code: '1' }, { code: '2' }, { code: '1' }, { code: '2' }]), ['1', '2']);
});

test('matchColumns maps Arabic and English headers', () => {
  assert.deepEqual(core.matchColumns(['كود المادة', 'اسم المادة', 'الوحدة', 'الرصيد']), { code: 0, name: 1, unit: 2, bookQty: 3 });
  assert.equal(core.matchColumns(['Name', 'Barcode']).code, 1);
  assert.equal(core.matchColumns(['x', 'y']).code, 0); // fallback
});

test('parseCSV handles quotes, semicolons, BOM', () => {
  assert.deepEqual(core.parseCSV('\uFEFFcode;name\n1;"a;b"\n2;plain'), [['code', 'name'], ['1', 'a;b'], ['2', 'plain']]);
  assert.deepEqual(core.parseCSV('a,b\r\n"say ""hi""",2'), [['a', 'b'], ['say "hi"', '2']]);
});

test('rowsToCatalog builds entries, skips blanks, reports duplicates', () => {
  const { entries, duplicates, skipped } = core.rowsToCatalog([
    ['الكود', 'الاسم', 'الرصيد'],
    ['100', 'مسمار', '٥٠'],
    ['100', 'مسمار مكرر', '10'],
    ['', '', ''],
    ['', 'بلا كود', '1'],
  ]);
  assert.equal(entries.length, 2);
  assert.equal(entries[0].bookQty, 50);
  assert.deepEqual(duplicates, ['100']);
  assert.equal(skipped, 2);
});

test('validateItem enforces qty/name/code limits', () => {
  assert.ok(core.validateItem({ code: '1', name: 'x', qty: '٥' }).ok);
  assert.ok(!core.validateItem({ code: '', name: 'x', qty: 1 }).ok);
  assert.ok(!core.validateItem({ code: '1', name: 'x', qty: -1 }).ok);
  assert.ok(!core.validateItem({ code: '1', name: 'x', qty: 1e12 }).ok);
  assert.ok(!core.validateItem({ code: 'x'.repeat(65), name: 'x', qty: 1 }).ok);
  assert.ok(!core.validateItem({ code: '1', name: 'x'.repeat(201), qty: 1 }).ok);
});

test('stockDiff computes counted minus book', () => {
  assert.equal(core.stockDiff({ qty: 8, bookQty: 10 }), -2);
  assert.equal(core.stockDiff({ qty: 8, bookQty: null }), null);
  assert.equal(core.stockDiff({ qty: 10, bookQty: 10 }), 0);
});

test('xlsx write/read roundtrip (Arabic, numbers, escaping)', async () => {
  const rows = [['الكود', 'الاسم', 'العدد'], ['001', 'مسمار <كبير> & "خاص"', 42], ['002', 'صامولة', 0]];
  const bytes = xlsx.writeXlsx(rows, 'الجرد');
  assert.equal(bytes[0], 0x50); assert.equal(bytes[1], 0x4B); // PK zip signature
  const back = await xlsx.readXlsx(bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength));
  assert.deepEqual(back, [['الكود', 'الاسم', 'العدد'], ['001', 'مسمار <كبير> & "خاص"', '42'], ['002', 'صامولة', '0']]);
});

test('toCSV escapes commas and quotes', () => {
  assert.equal(core.toCSV([['a', 'b,c'], ['"x"', 1]]), 'a,"b,c"\r\n"""x""",1');
});

test('xlsx writer uses sharedStrings, dimension, RTL view, valid ZIP timestamps', () => {
  const rows = [['الكود', 'الاسم', 'العدد'], ['0012345', 'مسمار', 7], ['0012345', 'مسمار', 7]];
  const bytes = xlsx.writeXlsx(rows, 'الجرد');
  const text = new TextDecoder().decode(bytes);
  assert.ok(text.includes('xl/sharedStrings.xml'), 'sharedStrings part present');
  assert.ok(text.includes('spreadsheetml.sharedStrings+xml'), 'sharedStrings content type');
  assert.ok(text.includes('relationships/sharedStrings'), 'sharedStrings relationship');
  assert.ok(!text.includes('inlineStr'), 'no inlineStr cells');
  assert.ok(text.includes('t="s"'), 'string cells reference shared strings');
  assert.ok(text.includes('<dimension ref="A1:C3"/>'), 'sheet dimension');
  assert.ok(text.includes('rightToLeft="1"'), 'RTL sheet view');
  assert.ok(text.includes('count="7" uniqueCount="5"'), 'shared string counts (deduped)');
  // First local file header: DOS time at +10, DOS date at +12 — must be non-zero/valid.
  const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
  assert.equal(view.getUint32(0, true), 0x04034b50);
  const dosDate = view.getUint16(12, true);
  assert.ok(dosDate !== 0, 'DOS date not zero');
  assert.ok(((dosDate >> 5) & 0xF) >= 1 && ((dosDate >> 5) & 0xF) <= 12, 'DOS month valid');
  assert.ok((dosDate & 0x1F) >= 1 && (dosDate & 0x1F) <= 31, 'DOS day valid');
});

test('exportFilename is unique/timestamped stocktake-YYYYMMDD-HHMM.ext', () => {
  const d = new Date(2026, 11, 30, 15, 50); // local time
  assert.equal(core.exportFilename('xlsx', d), 'stocktake-20261230-1550.xlsx');
  assert.equal(core.exportFilename('csv', d), 'stocktake-20261230-1550.csv');
  assert.equal(core.exportFilename('.xlsx', new Date(2027, 0, 5, 9, 7)), 'stocktake-20270105-0907.xlsx');
});

test('xlsx embeds photos (media + drawing + rels + content types) and styles/docProps', () => {
  const header = ['المستودع', 'الكود', 'اسم المادة', 'العدد المعدود', 'الكمية الدفترية', 'فرق الجرد', 'الوحدة', 'الموقع/الرف', 'ملاحظات', 'يوجد صورة', 'صورة المادة'];
  const rows = [header,
    ['الرئيسي', '0012345', 'مسمار', 7, 10, -3, 'حبة', 'رف 3', '', 'نعم', ''],
    ['الرئيسي', '002', 'صامولة', 5, '', '', '', '', '', 'لا', '']];
  const fakeJpeg = new Uint8Array([0xFF, 0xD8, 0xFF, 0xE0, 1, 2, 3, 0xFF, 0xD9]);
  const fakePng = new Uint8Array([0x89, 0x50, 0x4E, 0x47, 0x0D, 0x0A, 0x1A, 0x0A, 1, 2]);
  const bytes = xlsx.writeXlsx(rows, 'الجرد', [
    { row: 2, col: 11, ext: 'jpg', data: fakeJpeg, widthPx: 120, heightPx: 90 },
    { row: 3, col: 11, ext: 'png', data: fakePng },
    { row: 3, col: 11, ext: 'gif', data: fakePng }, // unsupported: must be dropped
  ], { colWidths: [16, 16, 28, 14, 16, 12, 10, 16, 24, 12, 20] });
  const text = new TextDecoder('utf-8', { fatal: false }).decode(bytes);
  for (const part of ['xl/media/image1.jpg', 'xl/media/image2.png', 'xl/drawings/drawing1.xml',
    'xl/drawings/_rels/drawing1.xml.rels', 'xl/worksheets/_rels/sheet1.xml.rels',
    'xl/styles.xml', 'docProps/core.xml', 'docProps/app.xml']) {
    assert.ok(text.includes(part), part + ' present');
  }
  assert.ok(!text.includes('image3'), 'unsupported gif image dropped');
  assert.ok(text.includes('Extension="jpg" ContentType="image/jpeg"'), 'jpg content type');
  assert.ok(text.includes('Extension="png" ContentType="image/png"'), 'png content type');
  assert.ok(text.includes('officedocument.drawing+xml'), 'drawing content type');
  assert.ok(text.includes('spreadsheetml.styles+xml'), 'styles content type');
  assert.ok(text.includes('relationships/styles'), 'styles relationship');
  assert.ok(text.includes('metadata/core-properties'), 'core props relationship');
  assert.ok(text.includes('relationships/extended-properties'), 'app props relationship');
  assert.ok(text.includes('<drawing r:id="rId1"/>'), 'worksheet drawing element');
  assert.ok(text.includes('Target="../drawings/drawing1.xml"'), 'sheet -> drawing rel');
  assert.ok(text.includes('Target="../media/image1.jpg"'), 'drawing -> media rel');
  assert.ok(text.includes('r:embed="rId1"') && text.includes('r:embed="rId2"'), 'blip embeds');
  assert.ok(text.includes('<xdr:col>10</xdr:col>'), 'anchored at photo column K (0-based 10)');
  assert.ok(text.includes('<xdr:row>1</xdr:row>'), 'anchored at first data row (0-based 1)');
  assert.ok(text.includes('cx="1143000"'), 'image ext 120px in EMUs');
  assert.ok(text.includes('fullCalcOnLoad="1"'), 'calcPr fullCalcOnLoad');
  assert.ok(text.includes('<pane ySplit="1"'), 'freeze top row');
  assert.ok(text.includes('<autoFilter ref="A1:K3"/>'), 'autoFilter range');
  assert.ok(text.includes('width="20" customWidth="1"'), 'photo column width');
  assert.ok(text.includes('ht="90" customHeight="1"'), 'photo row height');
  assert.ok(text.includes('ht="30" customHeight="1"'), 'header row height');
  assert.ok(text.includes('s="1"'), 'header style applied');
  assert.ok(!text.includes('inlineStr'), 'no inlineStr cells');
});

test('xlsx without images has no drawing/media parts but keeps styles/docProps', () => {
  const bytes = xlsx.writeXlsx([['الكود'], ['001']], 'الجرد');
  const text = new TextDecoder().decode(bytes);
  assert.ok(!text.includes('xl/media/'), 'no media');
  assert.ok(!text.includes('drawing1.xml'), 'no drawing');
  assert.ok(text.includes('xl/styles.xml') && text.includes('docProps/core.xml'), 'styles + docProps still present');
});

test('list with title lines, a barcode column and a code column', () => {
  const rows = [['تقرير الأصناف'], ['الباركود', 'رقم الصنف', 'اسم الصنف'], ['628100', '0451', 'كوع']];
  const { entries } = core.rowsToCatalog(rows.slice(core.findHeaderRow(rows)));
  assert.equal(entries.length, 1);
  assert.equal(entries[0].code, '0451');
  assert.equal(core.findInCatalog(entries, '628100').code, '0451');
  assert.equal(core.findInCatalog(entries, '451').name, 'كوع');
});
