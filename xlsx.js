/* Minimal local XLSX reader/writer — no external libraries.
   Writer: stored (uncompressed) ZIP entries with valid DOS timestamps,
   standard sharedStrings, styles, docProps, freeze pane, autoFilter,
   column widths, and optional embedded photos (xl/media + drawing).
   (inlineStr + zero timestamps render as an empty workbook in some phone
   Excel viewers, and a bare workbook without styles/docProps is rejected
   or shown blank by some stricter viewers — hence the full standard set.)
   Reader: first worksheet; stored or deflate entries; shared/inline strings. */
(function (root, factory) {
  const api = factory();
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  root.WSXlsx = api;
})(typeof self !== 'undefined' ? self : this, function () {
  'use strict';
  const enc = new TextEncoder(), dec = new TextDecoder();
  const CRC_TABLE = (() => { const t = new Int32Array(256);
    for (let n = 0; n < 256; n++) { let c = n; for (let k = 0; k < 8; k++) c = c & 1 ? 0xEDB88320 ^ (c >>> 1) : c >>> 1; t[n] = c; } return t; })();
  function crc32(bytes) { let c = 0xFFFFFFFF; for (let i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xFF] ^ (c >>> 8); return (c ^ 0xFFFFFFFF) >>> 0; }
  function esc(s) { return String(s == null ? '' : s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); }
  function unesc(s) { return String(s || '').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'")
    .replace(/&#x([0-9a-fA-F]+);/g, (_, h) => String.fromCodePoint(parseInt(h, 16)))
    .replace(/&#(\d+);/g, (_, d) => String.fromCodePoint(+d)).replace(/&amp;/g, '&'); }
  function colLetter(n) { let s = ''; n++; while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); } return s; }
  function colIndex(letters) { let n = 0; for (const ch of letters) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1; }
  const XML_DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n';
  const NS_MAIN = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main';
  const NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const EMU_PER_PX = 9525;

  function collectSharedStrings(rows) {
    const index = new Map(); const strings = []; let total = 0;
    for (const r of rows) for (const v of r) {
      if (v == null || v === '' || (typeof v === 'number' && Number.isFinite(v))) continue;
      total++;
      const s = String(v);
      if (!index.has(s)) { index.set(s, strings.length); strings.push(s); }
    }
    return { index, strings, total };
  }
  function sharedStringsXml(shared) {
    const body = shared.strings.map(s => '<si><t xml:space="preserve">' + esc(s) + '</t></si>').join('');
    return XML_DECL + '<sst xmlns="' + NS_MAIN + '" count="' + shared.total + '" uniqueCount="' + shared.strings.length + '">' + body + '</sst>';
  }
  // Style indexes: 0 = default, 1 = header (bold white on green, centred),
  // 2 = data (vertically centred, wrapped — readable in tall photo rows).
  function stylesXml() {
    return XML_DECL + '<styleSheet xmlns="' + NS_MAIN + '">'
      + '<fonts count="2">'
      + '<font><sz val="11"/><color theme="1"/><name val="Calibri"/><family val="2"/></font>'
      + '<font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/><family val="2"/></font>'
      + '</fonts>'
      + '<fills count="3"><fill><patternFill patternType="none"/></fill>'
      + '<fill><patternFill patternType="gray125"/></fill>'
      + '<fill><patternFill patternType="solid"><fgColor rgb="FF14532D"/><bgColor indexed="64"/></patternFill></fill></fills>'
      + '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
      + '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
      + '<cellXfs count="3">'
      + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
      + '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment horizontal="center" vertical="center" wrapText="1"/></xf>'
      + '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>'
      + '</cellXfs>'
      + '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
      + '</styleSheet>';
  }
  function defaultColWidths(rows, maxCols) {
    const widths = [];
    for (let ci = 0; ci < maxCols; ci++) {
      let longest = 0;
      for (const r of rows) longest = Math.max(longest, String(r[ci] == null ? '' : r[ci]).length);
      widths.push(Math.min(34, Math.max(13, longest + 3)));
    }
    return widths;
  }
  function sheetXml(rows, shared, opts) {
    const maxCols = rows.reduce((m, r) => Math.max(m, r.length), 0);
    const lastCol = colLetter(Math.max(0, maxCols - 1));
    const dimension = 'A1:' + lastCol + Math.max(1, rows.length);
    const widths = (opts.colWidths && opts.colWidths.length ? opts.colWidths : defaultColWidths(rows, maxCols));
    const cols = '<cols>' + widths.slice(0, maxCols).map((w, ci) =>
      '<col min="' + (ci + 1) + '" max="' + (ci + 1) + '" width="' + w + '" customWidth="1"/>').join('') + '</cols>';
    const imageRows = new Set((opts.images || []).map(im => im.row));
    const body = rows.map((r, ri) => {
      const rowNum = ri + 1;
      const height = ri === 0 ? 30 : (imageRows.has(rowNum) ? 90 : 0);
      const rowAttrs = ' r="' + rowNum + '"' + (height ? ' ht="' + height + '" customHeight="1"' : '');
      const cells = [];
      for (let ci = 0; ci < maxCols; ci++) {
        const v = r[ci];
        const ref = colLetter(ci) + rowNum;
        const style = ' s="' + (ri === 0 ? 1 : 2) + '"';
        if (v == null || v === '') cells.push('<c r="' + ref + '"' + style + '/>');
        else if (typeof v === 'number' && Number.isFinite(v)) cells.push('<c r="' + ref + '"' + style + '><v>' + v + '</v></c>');
        else cells.push('<c r="' + ref + '"' + style + ' t="s"><v>' + shared.index.get(String(v)) + '</v></c>');
      }
      return '<row' + rowAttrs + '>' + cells.join('') + '</row>';
    }).join('');
    const autoFilter = rows.length > 1 && maxCols > 0
      ? '<autoFilter ref="A1:' + lastCol + rows.length + '"/>' : '';
    const drawing = (opts.images && opts.images.length) ? '<drawing r:id="rId1"/>' : '';
    return XML_DECL + '<worksheet xmlns="' + NS_MAIN + '" xmlns:r="' + NS_R + '">'
      + '<sheetPr><tabColor rgb="FF14532D"/><pageSetUpPr fitToPage="1"/></sheetPr>'
      + '<dimension ref="' + dimension + '"/>'
      + '<sheetViews><sheetView workbookViewId="0" rightToLeft="1">'
      + '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
      + '<selection pane="bottomLeft" activeCell="A2" sqref="A2"/></sheetView></sheetViews>'
      + '<sheetFormatPr defaultRowHeight="15"/>'
      + cols
      + '<sheetData>' + body + '</sheetData>'
      + autoFilter
      + '<pageSetup paperSize="9" orientation="landscape" fitToWidth="1" fitToHeight="0"/>'
      + drawing
      + '</worksheet>';
  }
  function drawingXml(images) {
    const anchors = images.map((im, i) => {
      const cx = Math.round((im.widthPx || 110) * EMU_PER_PX);
      const cy = Math.round((im.heightPx || 110) * EMU_PER_PX);
      const col = Math.max(0, (im.col || 1) - 1);
      const row = Math.max(0, (im.row || 1) - 1);
      return '<xdr:oneCellAnchor>'
        + '<xdr:from><xdr:col>' + col + '</xdr:col><xdr:colOff>19050</xdr:colOff>'
        + '<xdr:row>' + row + '</xdr:row><xdr:rowOff>19050</xdr:rowOff></xdr:from>'
        + '<xdr:ext cx="' + cx + '" cy="' + cy + '"/>'
        + '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + (i + 2) + '" name="صورة المادة ' + (i + 1) + '"/>'
        + '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        + '<xdr:blipFill><a:blip r:embed="rId' + (i + 1) + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>'
        + '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>'
        + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
        + '<xdr:clientData/></xdr:oneCellAnchor>';
    }).join('');
    return XML_DECL + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"'
      + ' xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + NS_R + '">'
      + anchors + '</xdr:wsDr>';
  }
  function corePropsXml(now) {
    const iso = now.toISOString().replace(/\.\d+Z$/, 'Z');
    return XML_DECL + '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties"'
      + ' xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/"'
      + ' xmlns:dcmitype="http://purl.org/dc/dcmitype/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
      + '<dc:title>جرد المستودع</dc:title><dc:creator>برنامج جرد المستودع</dc:creator>'
      + '<cp:lastModifiedBy>برنامج جرد المستودع</cp:lastModifiedBy>'
      + '<dcterms:created xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:created>'
      + '<dcterms:modified xsi:type="dcterms:W3CDTF">' + iso + '</dcterms:modified></cp:coreProperties>';
  }
  function appPropsXml(sheetName) {
    return XML_DECL + '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"'
      + ' xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
      + '<Application>Warehouse Stocktake</Application>'
      + '<TitlesOfParts><vt:vector size="1" baseType="lpstr"><vt:lpstr>' + esc(sheetName) + '</vt:lpstr></vt:vector></TitlesOfParts>'
      + '</Properties>';
  }
  function dosDateTime(date) {
    const d = date && date.getFullYear() >= 1980 ? date : new Date(1980, 0, 1);
    return {
      time: (d.getHours() << 11) | (d.getMinutes() << 5) | Math.floor(d.getSeconds() / 2),
      date: ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate(),
    };
  }
  function zipStore(files) { // files: [{name, data:Uint8Array}]
    const stamp = dosDateTime(new Date());
    const chunks = [], central = []; let offset = 0;
    const u16 = v => new Uint8Array([v & 255, (v >> 8) & 255]);
    const u32 = v => new Uint8Array([v & 255, (v >> 8) & 255, (v >> 16) & 255, (v >>> 24) & 255]);
    const cat = parts => { const len = parts.reduce((a, p) => a + p.length, 0); const out = new Uint8Array(len); let o = 0; for (const p of parts) { out.set(p, o); o += p.length; } return out; };
    for (const f of files) {
      const name = enc.encode(f.name), crc = crc32(f.data);
      const local = cat([u32(0x04034b50), u16(20), u16(0x0800), u16(0), u16(stamp.time), u16(stamp.date), u32(crc), u32(f.data.length), u32(f.data.length), u16(name.length), u16(0), name, f.data]);
      chunks.push(local);
      central.push(cat([u32(0x02014b50), u16(20), u16(20), u16(0x0800), u16(0), u16(stamp.time), u16(stamp.date), u32(crc), u32(f.data.length), u32(f.data.length), u16(name.length), u16(0), u16(0), u16(0), u16(0), u32(0), u32(offset), name]));
      offset += local.length;
    }
    const centralBytes = cat(central);
    const end = cat([u32(0x06054b50), u16(0), u16(0), u16(files.length), u16(files.length), u32(centralBytes.length), u32(offset), u16(0)]);
    return cat([...chunks, centralBytes, end]);
  }
  // images: [{row, col (both 1-based sheet coordinates), data: Uint8Array,
  //           ext: 'jpg'|'png', widthPx?, heightPx?}]
  // options: {colWidths?: number[]}
  function writeXlsx(rows, sheetName, images, options) {
    const rawName = String(sheetName || 'Sheet1').slice(0, 31);
    const name = esc(rawName);
    const imgs = (images || []).filter(im => im && im.data && im.data.length && (im.ext === 'jpg' || im.ext === 'png'));
    const opts = Object.assign({}, options || {}, { images: imgs });
    const shared = collectSharedStrings(rows);
    const hasJpg = imgs.some(im => im.ext === 'jpg');
    const hasPng = imgs.some(im => im.ext === 'png');
    const contentTypes = XML_DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
      + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
      + '<Default Extension="xml" ContentType="application/xml"/>'
      + (hasJpg ? '<Default Extension="jpg" ContentType="image/jpeg"/>' : '')
      + (hasPng ? '<Default Extension="png" ContentType="image/png"/>' : '')
      + '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
      + '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
      + '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
      + '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
      + '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
      + '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>'
      + (imgs.length ? '<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>' : '')
      + '</Types>';
    const rootRels = XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="' + NS_R + '/officeDocument" Target="xl/workbook.xml"/>'
      + '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
      + '<Relationship Id="rId3" Type="' + NS_R + '/extended-properties" Target="docProps/app.xml"/>'
      + '</Relationships>';
    const workbook = XML_DECL + '<workbook xmlns="' + NS_MAIN + '" xmlns:r="' + NS_R + '">'
      + '<bookViews><workbookView xWindow="0" yWindow="0" windowWidth="12000" windowHeight="8000"/></bookViews>'
      + '<sheets><sheet name="' + name + '" sheetId="1" r:id="rId1"/></sheets>'
      + '<calcPr calcId="124519" fullCalcOnLoad="1"/></workbook>';
    const workbookRels = XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
      + '<Relationship Id="rId1" Type="' + NS_R + '/worksheet" Target="worksheets/sheet1.xml"/>'
      + '<Relationship Id="rId2" Type="' + NS_R + '/sharedStrings" Target="sharedStrings.xml"/>'
      + '<Relationship Id="rId3" Type="' + NS_R + '/styles" Target="styles.xml"/>'
      + '</Relationships>';
    const files = [
      { name: '[Content_Types].xml', data: enc.encode(contentTypes) },
      { name: '_rels/.rels', data: enc.encode(rootRels) },
      { name: 'docProps/core.xml', data: enc.encode(corePropsXml(new Date())) },
      { name: 'docProps/app.xml', data: enc.encode(appPropsXml(rawName)) },
      { name: 'xl/workbook.xml', data: enc.encode(workbook) },
      { name: 'xl/_rels/workbook.xml.rels', data: enc.encode(workbookRels) },
      { name: 'xl/sharedStrings.xml', data: enc.encode(sharedStringsXml(shared)) },
      { name: 'xl/styles.xml', data: enc.encode(stylesXml()) },
      { name: 'xl/worksheets/sheet1.xml', data: enc.encode(sheetXml(rows, shared, opts)) },
    ];
    if (imgs.length) {
      files.push({ name: 'xl/worksheets/_rels/sheet1.xml.rels', data: enc.encode(
        XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + '<Relationship Id="rId1" Type="' + NS_R + '/drawing" Target="../drawings/drawing1.xml"/></Relationships>') });
      files.push({ name: 'xl/drawings/drawing1.xml', data: enc.encode(drawingXml(imgs)) });
      files.push({ name: 'xl/drawings/_rels/drawing1.xml.rels', data: enc.encode(
        XML_DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        + imgs.map((im, i) => '<Relationship Id="rId' + (i + 1) + '" Type="' + NS_R + '/image" Target="../media/image' + (i + 1) + '.' + im.ext + '"/>').join('')
        + '</Relationships>') });
      imgs.forEach((im, i) => files.push({ name: 'xl/media/image' + (i + 1) + '.' + im.ext, data: im.data }));
    }
    return zipStore(files);
  }

  async function inflateRaw(bytes) {
    if (typeof DecompressionStream === 'undefined') throw new Error('inflate-unsupported');
    const stream = new Blob([bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
    return new Uint8Array(await new Response(stream).arrayBuffer());
  }
  async function unzip(bytes) {
    const view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    // Find End Of Central Directory
    let eocd = -1;
    for (let i = bytes.length - 22; i >= Math.max(0, bytes.length - 66000); i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd < 0) throw new Error('not-a-zip');
    const count = view.getUint16(eocd + 10, true);
    let p = view.getUint32(eocd + 16, true);
    const out = new Map();
    for (let i = 0; i < count; i++) {
      if (view.getUint32(p, true) !== 0x02014b50) break;
      const method = view.getUint16(p + 10, true);
      const compSize = view.getUint32(p + 20, true);
      const nameLen = view.getUint16(p + 28, true);
      const extraLen = view.getUint16(p + 30, true);
      const commentLen = view.getUint16(p + 32, true);
      const localOff = view.getUint32(p + 42, true);
      const name = dec.decode(bytes.subarray(p + 46, p + 46 + nameLen));
      const lNameLen = view.getUint16(localOff + 26, true);
      const lExtraLen = view.getUint16(localOff + 28, true);
      const dataStart = localOff + 30 + lNameLen + lExtraLen;
      const comp = bytes.subarray(dataStart, dataStart + compSize);
      if (method === 0) out.set(name, comp.slice());
      else if (method === 8) out.set(name, await inflateRaw(comp));
      else throw new Error('unsupported-compression');
      p += 46 + nameLen + extraLen + commentLen;
    }
    return out;
  }
  function parseSharedStrings(xml) {
    const strings = [];
    const siRe = /<si>([\s\S]*?)<\/si>/g; let m;
    while ((m = siRe.exec(xml))) {
      const parts = [...m[1].matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => unesc(x[1]));
      strings.push(parts.join(''));
    }
    return strings;
  }
  function parseSheet(xml, shared) {
    const rows = [];
    const rowRe = /<row[^>]*>([\s\S]*?)<\/row>/g; let rm;
    while ((rm = rowRe.exec(xml))) {
      const row = [];
      const cellRe = /<c\s+([^>]*?)(?:\/>|>([\s\S]*?)<\/c>)/g; let cm;
      while ((cm = cellRe.exec(rm[1]))) {
        const attrs = cm[1], inner = cm[2] || '';
        const ref = (attrs.match(/r="([A-Z]+)\d+"/) || [])[1];
        const type = (attrs.match(/t="([^"]+)"/) || [])[1] || 'n';
        let value = '';
        if (type === 'inlineStr') value = [...inner.matchAll(/<t[^>]*>([\s\S]*?)<\/t>/g)].map(x => unesc(x[1])).join('');
        else {
          const v = (inner.match(/<v>([\s\S]*?)<\/v>/) || [])[1];
          if (v != null) value = type === 's' ? (shared[+v] ?? '') : unesc(v);
        }
        const idx = ref ? colIndex(ref) : row.length;
        while (row.length < idx) row.push('');
        row[idx] = value;
      }
      if (row.some(c => String(c).trim() !== '')) rows.push(row);
    }
    return rows;
  }
  async function readXlsx(arrayBuffer) {
    const files = await unzip(new Uint8Array(arrayBuffer));
    const sharedXml = files.get('xl/sharedStrings.xml');
    const shared = sharedXml ? parseSharedStrings(dec.decode(sharedXml)) : [];
    let sheetName = [...files.keys()].find(n => /^xl\/worksheets\/sheet\d+\.xml$/.test(n));
    if (!sheetName) throw new Error('no-worksheet');
    return parseSheet(dec.decode(files.get(sheetName)), shared);
  }
  return { writeXlsx, readXlsx, crc32, colLetter };
});
