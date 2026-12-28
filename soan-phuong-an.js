/* Bộ máy soạn phương án: tạo tệp Word (DOCX), phân tích theo loại hình (ENGINE), trình bày văn bản (DOCS). Lấy từ trang Lập hồ sơ PCCC cơ sở. */
/* ===== Bộ tạo file Word (.docx) và nén .zip, chạy hoàn toàn trong trình duyệt ===== */
var DOCX = (function () {
  'use strict';

  /* ---------- Nén ZIP (lưu trữ không nén, chuẩn PKZIP) ---------- */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(bytes) {
    var c = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) c = CRC_TABLE[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
    return (c ^ 0xffffffff) >>> 0;
  }
  var enc = new TextEncoder();
  function toBytes(x) { return typeof x === 'string' ? enc.encode(x) : x; }

  function zip(files) { // files: [{name, data(string|Uint8Array)}]
    var d = new Date();
    var dosTime = (d.getHours() << 11) | (d.getMinutes() << 5) | (d.getSeconds() >> 1);
    var dosDate = ((d.getFullYear() - 1980) << 9) | ((d.getMonth() + 1) << 5) | d.getDate();
    var parts = [], central = [], offset = 0;
    files.forEach(function (f) {
      var name = enc.encode(f.name), data = toBytes(f.data), crc = crc32(data);
      var h = new DataView(new ArrayBuffer(30));
      h.setUint32(0, 0x04034b50, true); h.setUint16(4, 20, true); h.setUint16(6, 0x0800, true);
      h.setUint16(8, 0, true); h.setUint16(10, dosTime, true); h.setUint16(12, dosDate, true);
      h.setUint32(14, crc, true); h.setUint32(18, data.length, true); h.setUint32(22, data.length, true);
      h.setUint16(26, name.length, true); h.setUint16(28, 0, true);
      parts.push(new Uint8Array(h.buffer), name, data);
      var c = new DataView(new ArrayBuffer(46));
      c.setUint32(0, 0x02014b50, true); c.setUint16(4, 20, true); c.setUint16(6, 20, true);
      c.setUint16(8, 0x0800, true); c.setUint16(10, 0, true); c.setUint16(12, dosTime, true);
      c.setUint16(14, dosDate, true); c.setUint32(16, crc, true); c.setUint32(20, data.length, true);
      c.setUint32(24, data.length, true); c.setUint16(28, name.length, true);
      c.setUint32(42, offset, true);
      central.push(new Uint8Array(c.buffer), name);
      offset += 30 + name.length + data.length;
    });
    var cdSize = central.reduce(function (s, a) { return s + a.length; }, 0);
    var e = new DataView(new ArrayBuffer(22));
    e.setUint32(0, 0x06054b50, true); e.setUint16(8, files.length, true); e.setUint16(10, files.length, true);
    e.setUint32(12, cdSize, true); e.setUint32(16, offset, true);
    var all = parts.concat(central, [new Uint8Array(e.buffer)]);
    var total = all.reduce(function (s, a) { return s + a.length; }, 0);
    var out = new Uint8Array(total), p = 0;
    all.forEach(function (a) { out.set(a, p); p += a.length; });
    return out;
  }

  /* ---------- Dựng nội dung WordprocessingML ---------- */
  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F]/g, '')
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  var CM = 567; // twips mỗi cm

  // run: {t, b, i, u, sz, caps}
  function runXml(r) {
    if (typeof r === 'string') r = { t: r };
    var pr = '';
    if (r.b) pr += '<w:b/><w:bCs/>';
    if (r.i) pr += '<w:i/><w:iCs/>';
    if (r.u) pr += '<w:u w:val="single"/>';
    if (r.sz) pr += '<w:sz w:val="' + Math.round(r.sz * 2) + '"/><w:szCs w:val="' + Math.round(r.sz * 2) + '"/>';
    var out = '', pieces = String(r.t == null ? '' : r.t).split('\t');
    pieces.forEach(function (piece, k) {
      if (k > 0) out += '<w:tab/>';
      if (piece) out += '<w:t xml:space="preserve">' + esc(piece) + '</w:t>';
    });
    if (r.br) out += '<w:br/>';
    return '<w:r>' + (pr ? '<w:rPr>' + pr + '</w:rPr>' : '') + out + '</w:r>';
  }

  // o: {align, b, i, sz, first(cm), left(cm), right(cm), before(pt), after(pt), line(1.0..), keepNext, borderBottom, pageBreak, tabs:[{pos(cm), align, leader}]}
  function p(content, o) {
    o = o || {};
    var runs = Array.isArray(content) ? content : [content == null ? '' : content];
    var ppr = '';
    if (o.keepNext) ppr += '<w:keepNext/>';
    if (o.pageBreak) ppr += '<w:pageBreakBefore/>';
    if (o.borderBottom) ppr += '<w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="000000"/></w:pBdr>';
    if (o.tabs) ppr += '<w:tabs>' + o.tabs.map(function (t) {
      return '<w:tab w:val="' + (t.align || 'left') + '"' + (t.leader ? ' w:leader="' + t.leader + '"' : '') + ' w:pos="' + Math.round(t.pos * CM) + '"/>';
    }).join('') + '</w:tabs>';
    var sp = '<w:spacing w:before="' + Math.round((o.before || 0) * 20) + '" w:after="' + Math.round((o.after == null ? 3 : o.after) * 20) + '"' +
      ' w:line="' + Math.round((o.line || 1.15) * 240) + '" w:lineRule="auto"/>';
    ppr += sp;
    if (o.first || o.left || o.right || o.hanging) {
      ppr += '<w:ind w:left="' + Math.round((o.left || 0) * CM) + '" w:right="' + Math.round((o.right || 0) * CM) + '"' +
        (o.hanging ? ' w:hanging="' + Math.round(o.hanging * CM) + '"' : ' w:firstLine="' + Math.round((o.first || 0) * CM) + '"') + '/>';
    }
    if (o.align) ppr += '<w:jc w:val="' + o.align + '"/>';
    var base = { b: o.b, i: o.i, sz: o.sz, u: o.u };
    var rx = runs.map(function (r) {
      if (typeof r === 'string') r = { t: r };
      return runXml(Object.assign({}, base, r));
    }).join('');
    return '<w:p><w:pPr>' + ppr + '</w:pPr>' + rx + '</w:p>';
  }

  // Đoạn văn bản nhiều dòng -> nhiều đoạn, căn đều, thụt đầu dòng
  function paras(text, o) {
    o = o || {};
    var lines = String(text || '').replace(/\r/g, '').split('\n');
    var out = [];
    lines.forEach(function (line) {
      if (!line.trim()) return;
      var t = line.replace(/\s+$/, '');
      var isHead = /^Điều\s+\d+\./.test(t);
      if (isHead && o.dieuBold !== false) {
        var m = t.match(/^(Điều\s+\d+\.[^\n]*)$/);
        out.push(p([{ t: m[1], b: true }], Object.assign({ align: 'both', first: 1, after: 3, keepNext: true }, o.pOpts || {})));
      } else {
        out.push(p(t, Object.assign({ align: 'both', first: 1, after: 3 }, o.pOpts || {})));
      }
    });
    return out.join('');
  }

  // Bảng. rows: [[cell,...],...]; cell: string | {c: string|[xml paragraphs], b, align, span, w, shade, i}
  function table(rows, o) {
    o = o || {};
    var widths = o.widths; // twips
    var total = widths.reduce(function (a, b) { return a + b; }, 0);
    var border = o.borders === false ? 'nil' : 'single';
    var bd = function (n) { return '<w:' + n + ' w:val="' + border + '" w:sz="4" w:space="0" w:color="000000"/>'; };
    var tblPr = '<w:tblPr><w:tblW w:w="' + total + '" w:type="dxa"/>' + (o.center ? '<w:jc w:val="center"/>' : '') +
      '<w:tblBorders>' + bd('top') + bd('left') + bd('bottom') + bd('right') + bd('insideH') + bd('insideV') + '</w:tblBorders>' +
      '<w:tblLayout w:type="fixed"/><w:tblCellMar><w:left w:w="85" w:type="dxa"/><w:right w:w="85" w:type="dxa"/></w:tblCellMar></w:tblPr>';
    var grid = '<w:tblGrid>' + widths.map(function (w) { return '<w:gridCol w:w="' + w + '"/>'; }).join('') + '</w:tblGrid>';
    var body = rows.map(function (row, ri) {
      var col = 0;
      var trPr = (ri === 0 && o.header) ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>';
      var cells = row.map(function (cell) {
        if (cell == null || typeof cell !== 'object') cell = { c: cell == null ? '' : String(cell) };
        var span = cell.span || 1;
        var w = 0; for (var k = 0; k < span; k++) w += widths[col + k] || 0;
        col += span;
        var tcPr = '<w:tcW w:w="' + w + '" w:type="dxa"/>' + (span > 1 ? '<w:gridSpan w:val="' + span + '"/>' : '') +
          (cell.shade ? '<w:shd w:val="clear" w:color="auto" w:fill="' + cell.shade + '"/>' : '') + '<w:vAlign w:val="' + (cell.valign || 'center') + '"/>';
        var inner;
        if (Array.isArray(cell.c)) inner = cell.c.join('');
        else {
          var bold = cell.b != null ? cell.b : (ri === 0 && o.header);
          var lines = String(cell.c).split('\n');
          inner = lines.map(function (ln) {
            return p(ln, { align: cell.align || ((ri === 0 && o.header) ? 'center' : 'left'), b: bold, i: cell.i, sz: o.sz || cell.sz, after: 0, line: 1.05 });
          }).join('');
        }
        return '<w:tc><w:tcPr>' + tcPr + '</w:tcPr>' + (inner || p('')) + '</w:tc>';
      }).join('');
      return '<w:tr>' + trPr + cells + '</w:tr>';
    }).join('');
    return '<w:tbl>' + tblPr + grid + body + '</w:tbl>';
  }

  function pageBreak() { return '<w:p><w:r><w:br w:type="page"/></w:r></w:p>'; }

  /* ---------- Đóng gói file .docx ---------- */
  var STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:styles xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">' +
    '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>' +
    '<w:sz w:val="28"/><w:szCs w:val="28"/><w:lang w:val="vi-VN" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:after="60" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>' +
    '<w:style w:type="paragraph" w:styleId="Header"><w:name w:val="header"/><w:basedOn w:val="Normal"/></w:style>' +
    '<w:style w:type="table" w:default="1" w:styleId="TableNormal"><w:name w:val="Normal Table"/><w:uiPriority w:val="99"/><w:semiHidden/>' +
    '<w:tblPr><w:tblInd w:w="0" w:type="dxa"/><w:tblCellMar><w:top w:w="0" w:type="dxa"/><w:left w:w="108" w:type="dxa"/><w:bottom w:w="0" w:type="dxa"/><w:right w:w="108" w:type="dxa"/></w:tblCellMar></w:tblPr></w:style>' +
    '</w:styles>';
  var SETTINGS = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:settings xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:zoom w:percent="100"/>' +
    '<w:defaultTabStop w:val="720"/><w:characterSpacingControl w:val="doNotCompress"/><w:compat><w:compatSetting w:name="compatibilityMode" w:uri="http://schemas.microsoft.com/office/word" w:val="15"/></w:compat></w:settings>';
  var HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:pStyle w:val="Header"/><w:jc w:val="center"/></w:pPr>' +
    '<w:r><w:fldChar w:fldCharType="begin"/></w:r><w:r><w:instrText xml:space="preserve"> PAGE </w:instrText></w:r><w:r><w:fldChar w:fldCharType="separate"/></w:r>' +
    '<w:r><w:t>2</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/></w:r></w:p></w:hdr>';
  var EMPTY_HEADER = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:hdr xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:p><w:pPr><w:pStyle w:val="Header"/></w:pPr></w:p></w:hdr>';

  // o: {landscape, title, pageBorder}
  function build(bodyXml, o) {
    o = o || {};
    var W = 11906, H = 16838;
    var pg = o.landscape ? '<w:pgSz w:w="' + H + '" w:h="' + W + '" w:orient="landscape"/>' : '<w:pgSz w:w="' + W + '" w:h="' + H + '"/>';
    var mar = o.landscape
      ? '<w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1418" w:header="567" w:footer="567" w:gutter="0"/>'
      : '<w:pgMar w:top="1134" w:right="1077" w:bottom="1134" w:left="1701" w:header="567" w:footer="567" w:gutter="0"/>';
    var borders = o.pageBorder ? '<w:pgBorders w:offsetFrom="page"><w:top w:val="double" w:sz="6" w:space="24" w:color="000000"/><w:left w:val="double" w:sz="6" w:space="24" w:color="000000"/><w:bottom w:val="double" w:sz="6" w:space="24" w:color="000000"/><w:right w:val="double" w:sz="6" w:space="24" w:color="000000"/></w:pgBorders>' : '';
    var sect = '<w:sectPr><w:headerReference w:type="default" r:id="rIdH1"/><w:headerReference w:type="first" r:id="rIdH2"/>' + pg + mar + borders +
      '<w:cols w:space="720"/><w:titlePg/></w:sectPr>';
    var doc = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
      '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
      '<w:body>' + bodyXml + sect + '</w:body></w:document>';
    var now = new Date().toISOString().replace(/\.\d+Z$/, 'Z');
    var files = [
      { name: '[Content_Types].xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
        '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
        '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>' +
        '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
        '<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>' +
        '<Override PartName="/docProps/app.xml" ContentType="application/vnd.openxmlformats-officedocument.extended-properties+xml"/>' +
        '</Types>' },
      { name: '_rels/.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>' +
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/extended-properties" Target="docProps/app.xml"/>' +
        '</Relationships>' },
      { name: 'docProps/core.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" xmlns:dc="http://purl.org/dc/elements/1.1/" xmlns:dcterms="http://purl.org/dc/terms/" xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">' +
        '<dc:title>' + esc(o.title || '') + '</dc:title><dc:creator>Hệ thống lập hồ sơ PCCC</dc:creator>' +
        '<dcterms:created xsi:type="dcterms:W3CDTF">' + now + '</dcterms:created><dcterms:modified xsi:type="dcterms:W3CDTF">' + now + '</dcterms:modified></cp:coreProperties>' },
      { name: 'docProps/app.xml', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties"><Application>Microsoft Office Word</Application></Properties>' },
      { name: 'word/_rels/document.xml.rels', data: '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/settings" Target="settings.xml"/>' +
        '<Relationship Id="rIdH1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header1.xml"/>' +
        '<Relationship Id="rIdH2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/header" Target="header2.xml"/>' +
        '</Relationships>' },
      { name: 'word/document.xml', data: doc },
      { name: 'word/styles.xml', data: STYLES },
      { name: 'word/settings.xml', data: SETTINGS },
      { name: 'word/header1.xml', data: HEADER },
      { name: 'word/header2.xml', data: EMPTY_HEADER }
    ];
    return zip(files);
  }

  return { zip: zip, p: p, paras: paras, table: table, pageBreak: pageBreak, build: build, esc: esc, CM: CM };
})();

;
/* ===== Phân tích phiếu khảo sát theo quy tắc nghiệp vụ, soạn nội dung hồ sơ ===== */
var ENGINE = (function () {
  'use strict';

  var CB = function (x) { return '[CẦN BỔ SUNG: ' + x + ']'; };
  var n2 = function (n) { n = Math.round(Number(n) || 0); return n < 10 ? '0' + n : String(n); };
  var num = function (v) { var x = parseFloat(String(v == null ? '' : v).replace(',', '.')); return isNaN(x) ? null : x; };
  var fmt = function (v) { var x = num(v); return x == null ? '' : String(Math.round(x * 10) / 10).replace('.', ','); };
  var lc = function (s) { return String(s || '').toLowerCase(); };
  var trim = function (s) { return String(s || '').trim(); };
  var list = function (arr) {
    arr = arr.filter(Boolean);
    if (arr.length <= 1) return arr.join('');
    return arr.slice(0, -1).join(', ') + ' và ' + arr[arr.length - 1];
  };
  var nm = function (s) { s = String(s || '').trim(); if (/^.[A-ZĐ0-9]/.test(s)) return s; return s.charAt(0).toLocaleLowerCase('vi') + s.slice(1); };
  var oTen = function (a) { return nm(a.ten) + (/tầng/i.test(a.ten) ? '' : ' tầng ' + a.tang); };
  var cap = function (s) { s = String(s || ''); return s.charAt(0).toUpperCase() + s.slice(1); };

  /* ---------- Loại khu vực ---------- */
  var KIND = {
    trungbay: { label: 'Khu trưng bày, bán hàng', g: 'a', use: 'trưng bày, bán hàng' },
    sanxuat: { label: 'Khu sản xuất, gia công', g: 'a', use: 'sản xuất, gia công' },
    gas: { label: 'Khu chứa, bán bình gas', g: 'a', use: 'chứa, bán bình khí đốt hoá lỏng (gas)' },
    bomxang: { label: 'Khu cột bơm, bể chứa xăng dầu', g: 'a', use: 'bán lẻ xăng dầu' },
    o: { label: 'Khu để ở (ngủ, sinh hoạt)', g: 'b', use: 'để ở, ngủ nghỉ, sinh hoạt' },
    bep: { label: 'Bếp nấu ăn gia đình', g: 'b', use: 'nấu ăn phục vụ sinh hoạt' },
    tho: { label: 'Nơi thờ cúng', g: 'b', use: 'thờ cúng' },
    kho: { label: 'Kho hàng hoá, vật tư', g: 'c', use: 'chứa hàng hoá, vật tư' },
    xe: { label: 'Nơi để xe', g: 'd', use: 'để xe' },
    vanphong: { label: 'Phòng làm việc', g: 'dd', use: 'làm việc' },
    lophoc: { label: 'Phòng học', g: 'dd', use: 'dạy và học' },
    phonghat: { label: 'Phòng hát karaoke', g: 'e', use: 'kinh doanh dịch vụ karaoke' },
    phongnghi: { label: 'Phòng nghỉ lưu trú', g: 'e', use: 'phục vụ khách lưu trú' },
    anuong: { label: 'Khu phục vụ ăn uống', g: 'e', use: 'phục vụ khách ăn uống' },
    bepkd: { label: 'Bếp phục vụ kinh doanh', g: 'e', use: 'chế biến món ăn phục vụ kinh doanh' },
    letan: { label: 'Quầy lễ tân, thu ngân', g: 'e', use: 'đón tiếp, thanh toán' },
    khambenh: { label: 'Phòng khám, điều trị', g: 'e', use: 'khám, chữa bệnh' },
    dien: { label: 'Phòng, tủ điện, máy phát', g: 'g', use: 'đặt thiết bị điện' },
    khac: { label: 'Khu vực khác', g: 'g', use: 'phục vụ hoạt động của cơ sở' }
  };
  var GROUP = {
    a: 'Đối với công năng sản xuất, kinh doanh', b: 'Đối với công năng để ở', c: 'Đối với công năng kho bãi',
    d: 'Đối với công năng gara, bãi để xe', dd: 'Đối với công năng văn phòng, trường học', e: 'Đối với công năng dịch vụ', g: 'Đối với công năng khác'
  };

  /* ---------- Hồ sơ loại hình ---------- */
  var A = function (ten, loai, tang, dt, vd) { return { ten: ten, loai: loai, tang: tang, dt: dt, vd: vd }; };
  var PROFILE = {
    taphoa: { label: 'Nhà ở kết hợp kinh doanh tạp hoá', nganh: 'Kinh doanh tạp hoá, hàng tiêu dùng', staff: 'người làm việc', night: 'thành viên gia đình', khach: 'khách mua hàng',
      th1: 'dien', th2: 'kho', tn: ['hangDo', 'nga', 'dienGiat'],
      areas: [A('Khu trưng bày, bán hàng', 'trungbay', 1, '', 'bánh kẹo, mì gói, đồ uống đóng chai, dầu ăn, giấy vệ sinh, bao bì nilon, thùng carton, bật lửa; tủ mát, tủ đông'),
        A('Kho hàng', 'kho', 1, '', 'thùng carton, hàng hoá đóng gói bằng giấy và nilon'), A('Bếp nấu ăn', 'bep', 1, '', 'bếp gas, 01 bình gas 12 kg'),
        A('Phòng ngủ, sinh hoạt gia đình', 'o', 2, '', 'giường, chăn, đệm, tủ quần áo, quạt, điều hoà')] },
    dienmay: { label: 'Nhà ở kết hợp kinh doanh điện máy, điện tử', nganh: 'Kinh doanh điện máy, đồ điện gia dụng', staff: 'nhân viên bán hàng', night: 'thành viên gia đình', khach: 'khách mua hàng',
      th1: 'dien', th2: 'kho', tn: ['hangDo', 'dienGiat', 'nga'],
      areas: [A('Khu trưng bày, bán hàng', 'trungbay', 1, '', 'tivi, tủ lạnh, quạt, nồi cơm điện, bình nóng lạnh, vỏ hộp carton, xốp chèn, pin; thiết bị đang cắm điện để trưng bày, chạy thử'),
        A('Kho hàng', 'kho', 1, '', 'hàng điện máy đóng hộp carton, xốp chèn, nilon'), A('Phòng ngủ, sinh hoạt gia đình', 'o', 2, '', 'giường, chăn, đệm, tủ quần áo')] },
    nhaokd: { label: 'Nhà ở kết hợp kinh doanh (loại khác)', nganh: 'Kinh doanh hàng hoá', staff: 'người làm việc', night: 'thành viên gia đình', khach: 'khách mua hàng',
      th1: 'dien', th2: 'trungbayDem', tn: ['hangDo', 'nga', 'dienGiat'],
      areas: [A('Khu trưng bày, bán hàng', 'trungbay', 1, '', ''), A('Phòng ngủ, sinh hoạt gia đình', 'o', 2, '', 'giường, chăn, đệm, tủ quần áo')] },
    karaoke: { label: 'Cơ sở kinh doanh dịch vụ karaoke', nganh: 'Kinh doanh dịch vụ karaoke', staff: 'nhân viên phục vụ', night: 'nhân viên trực', khach: 'khách hát',
      th1: 'phonghat', th2: 'kho', tn: ['dienGiat', 'nga'],
      areas: [A('Quầy lễ tân, thu ngân', 'letan', 1, '', 'bàn quầy, máy tính, tủ đồ uống'), A('Phòng hát karaoke', 'phonghat', 1, '', 'ghế sofa bọc da, nỉ; vật liệu tiêu âm bằng mút, xốp; thảm trải sàn, rèm; dàn âm thanh, màn hình, đèn trang trí'),
        A('Kho đồ uống', 'kho', 1, '', 'két bia, nước ngọt, thùng carton'), A('Phòng ngủ, sinh hoạt gia đình', 'o', 3, '', 'giường, chăn, đệm, tủ quần áo')] },
    nhanghi: { label: 'Nhà nghỉ, cơ sở lưu trú', nganh: 'Kinh doanh dịch vụ lưu trú', staff: 'nhân viên', night: 'nhân viên trực lễ tân', khach: 'khách lưu trú',
      th1: 'dien', th2: 'phongnghi', tn: ['dienGiat', 'nga'],
      areas: [A('Quầy lễ tân', 'letan', 1, '', 'bàn quầy, máy tính, tủ đồ'), A('Nơi để xe', 'xe', 1, '', 'xe máy của khách và gia đình'),
        A('Các phòng nghỉ', 'phongnghi', 2, '', 'giường, đệm, chăn ga, rèm cửa, tivi, điều hoà, bình nóng lạnh')] },
    anuong: { label: 'Nhà hàng, quán ăn uống', nganh: 'Kinh doanh dịch vụ ăn uống', staff: 'nhân viên phục vụ', night: 'thành viên gia đình', khach: 'khách ăn uống',
      th1: 'bep', th2: 'trungbayDem', tn: ['bong', 'dienGiat', 'nga'],
      areas: [A('Khu phục vụ ăn uống', 'anuong', 1, '', 'bàn, ghế gỗ, nhựa; rèm, quạt, điều hoà'), A('Bếp phục vụ kinh doanh', 'bepkd', 1, '', 'bếp gas công nghiệp, bình gas 45 kg, dầu ăn, chụp hút khói'),
        A('Kho thực phẩm, đồ uống', 'kho', 1, '', 'két bia, nước ngọt, thùng carton, gạo, dầu ăn')] },
    gas: { label: 'Cửa hàng kinh doanh khí đốt hoá lỏng (gas)', nganh: 'Kinh doanh khí đốt hoá lỏng (gas) và bếp gas', staff: 'người làm việc', night: 'thành viên gia đình', khach: 'khách mua hàng',
      th1: 'gasRo', th2: 'kho', tn: ['ngatGas', 'binhGasDo', 'nga'],
      areas: [A('Khu chứa, bán bình gas', 'gas', 1, '', 'bình gas 12 kg, bình gas 45 kg, bếp gas, van, dây dẫn gas'), A('Phòng ngủ, sinh hoạt gia đình', 'o', 2, '', 'giường, chăn, đệm, tủ quần áo')] },
    xangdau: { label: 'Cửa hàng xăng dầu', nganh: 'Kinh doanh xăng dầu', staff: 'nhân viên bán hàng', night: 'nhân viên trực', khach: 'khách đổ xăng',
      th1: 'xangBom', th2: 'dienDem', tn: ['tranXang', 'giaoThong', 'nga'],
      areas: [A('Khu cột bơm, bể chứa xăng dầu', 'bomxang', 1, '', 'cột bơm, bể chứa ngầm xăng, dầu diesel, dầu nhớt'), A('Phòng bán hàng, làm việc', 'vanphong', 1, '', 'bàn ghế, máy tính, sổ sách, dầu nhớt đóng can')] },
    xuong: { label: 'Xưởng sản xuất, gia công', nganh: 'Sản xuất, gia công', staff: 'công nhân', night: 'người trông coi', khach: 'khách',
      th1: 'xuong', th2: 'kho', tn: ['tnMay', 'hangDo', 'dienGiat'],
      areas: [A('Khu sản xuất, gia công', 'sanxuat', 1, '', 'gỗ, mùn cưa, dăm bào; máy cưa, máy bào, máy chà nhám'), A('Kho nguyên liệu, thành phẩm', 'kho', 1, '', 'gỗ, ván ép, sản phẩm hoàn thiện, sơn, dung môi')] },
    kho: { label: 'Kho hàng hoá', nganh: 'Lưu giữ hàng hoá', staff: 'người làm việc', night: 'người trông coi', khach: 'người đến giao nhận hàng',
      th1: 'dien', th2: 'kho', tn: ['hangDo', 'nga', 'dienGiat'],
      areas: [A('Kho hàng', 'kho', 1, '', '')] },
    truong: { label: 'Trường học, nhà trẻ', nganh: 'Giáo dục, đào tạo', staff: 'giáo viên, nhân viên', night: 'bảo vệ', khach: 'học sinh',
      th1: 'dien', th2: 'kho', tn: ['nga', 'dienGiat', 'sapDo'],
      areas: [A('Các phòng học', 'lophoc', 1, '', 'bàn ghế gỗ, sách vở, rèm cửa, quạt, đèn, tivi'), A('Phòng làm việc, phòng hội đồng', 'vanphong', 1, '', 'bàn ghế, tủ hồ sơ, máy tính'),
        A('Kho, thư viện', 'kho', 1, '', 'sách, hồ sơ, đồ dùng học tập')] },
    truso: { label: 'Trụ sở cơ quan, văn phòng', nganh: 'Hoạt động quản lý, hành chính', staff: 'cán bộ, nhân viên', night: 'bảo vệ', khach: 'người dân đến làm việc',
      th1: 'dien', th2: 'kho', tn: ['dienGiat', 'nga'],
      areas: [A('Các phòng làm việc', 'vanphong', 1, '', 'bàn ghế, tủ hồ sơ, máy tính, máy in, điều hoà'), A('Kho lưu trữ hồ sơ', 'kho', 1, '', 'hồ sơ, tài liệu giấy, giá kệ'),
        A('Hội trường', 'khac', 2, '', 'bàn ghế, rèm, phông, hệ thống âm thanh')] },
    yte: { label: 'Cơ sở y tế (trạm y tế, phòng khám)', nganh: 'Khám, chữa bệnh', staff: 'nhân viên y tế', night: 'nhân viên trực', khach: 'người bệnh và người nhà',
      th1: 'dien', th2: 'kho', tn: ['dienGiat', 'nga'],
      areas: [A('Các phòng khám, điều trị', 'khambenh', 1, '', 'giường bệnh, tủ thuốc, thiết bị y tế dùng điện, bình ô xy y tế'), A('Kho thuốc, vật tư y tế', 'kho', 1, '', 'thuốc, bông băng, cồn y tế, hộp giấy')] }
  };

  /* ---------- Nhận diện chất cháy từ mô tả ---------- */
  var FLAG = {
    giay: /giấy|carton|bìa|sách|vở|hồ sơ|tài liệu|vàng mã/, vai: /vải|quần áo|chăn|đệm|rèm|thảm|nỉ|bông|nệm|ga |ga,|sofa|gối/,
    nhua: /nhựa|nilon|ni lông|xốp|mút|cao su|pvc|da nhân tạo|bọc da|bao bì|tiêu âm|vỏ hộp/, go: /gỗ|mùn|dăm|tre|nứa|ván|mdf/,
    gas: /gas|khí đốt|lpg/, xang: /xăng|diesel|dầu hoả|dầu hỏa|dầu nhớt|nhớt/, dauan: /dầu ăn|mỡ/, son: /sơn|dung môi|xăng thơm|keo|vecni|véc ni|thinner|tinner/,
    con: /cồn|rượu/, batlua: /bật lửa|diêm/, pin: /pin|ắc quy|lithium/,
    dientu: /tivi|tủ lạnh|tủ mát|tủ đông|quạt|điều hoà|điều hòa|loa|âm thanh|âm ly|màn hình|bình nóng lạnh|nồi cơm|máy tính|máy in|thiết bị|đèn/,
    oxy: /ô xy|oxy|ôxy/, hoachat: /hoá chất|hóa chất|thuốc trừ sâu|thuốc bảo vệ thực vật|phân bón/, may: /máy cưa|máy bào|máy cắt|máy hàn|máy mài|máy chà|máy khoan|máy may|máy nén/
  };
  function flags(text) { var t = lc(text), f = {}; Object.keys(FLAG).forEach(function (k) { f[k] = FLAG[k].test(t); }); return f; }

  /* ---------- Tiện ích dữ liệu khảo sát ---------- */
  function ctx(S) {
    var c = {};
    c.S = S;
    c.P = PROFILE[S.coSo.loaiHinh] || PROFILE.nhaokd;
    c.areas = (S.khuVuc || []).filter(function (a) { return trim(a.ten) || trim(a.loai); }).map(function (a) {
      var k = KIND[a.loai] || KIND.khac;
      return { ten: trim(a.ten) || k.label, loai: KIND[a.loai] ? a.loai : 'khac', tang: num(a.tang) || 1, dt: num(a.dt), vd: trim(a.vd), k: k, f: flags(a.vd + ' ' + (a.ten || '')) };
    });
    c.soTang = num(S.ct.soTang);
    c.nguLai = num(S.nguoi.nguLai);
    c.lamViec = num(S.nguoi.lamViec);
    c.khach = num(S.nguoi.khachMax);
    c.soLoi = num(S.thoatNan.soLoi);
    c.xeDien = num(S.sinhHoat.xeDien) || 0;
    c.xeMay = num(S.sinhHoat.xeMay) || 0;
    c.gasSo = num(S.nguyHiem.gasSo) || 0;
    var pts = (S.pt || []).filter(function (x) { return trim(x.ten); });
    c.pts = pts;
    c.binh = pts.filter(function (x) { return /bình/.test(nm(x.ten)) && /chữa cháy|bột|co2|khí|foam|bọt/.test(nm(x.ten)); });
    c.binhSo = c.binh.reduce(function (s, x) { return s + (num(x.sl) || 1); }, 0);
    c.binhBot = c.binh.some(function (x) { return /bột/.test(nm(x.ten)); });
    c.binhCO2 = c.binh.some(function (x) { return /co2|khí/.test(nm(x.ten)); });
    c.noiQuy = pts.some(function (x) { return /nội quy|tiêu lệnh/.test(nm(x.ten)); });
    c.chan = pts.some(function (x) { return /chăn/.test(nm(x.ten)); });
    c.binhText = c.binh.length ? list(c.binh.map(function (x) { return n2(num(x.sl) || 1) + ' ' + nm(x.ten).replace(/^\d+\s*/, '') + (trim(x.viTri) ? ' (đặt tại ' + trim(x.viTri) + ')' : ''); })) : '';
    c.binhNgan = c.binh.length ? (c.binhSo > 0 ? n2(c.binhSo) + ' bình chữa cháy xách tay hiện có' : 'bình chữa cháy xách tay hiện có') : '';
    c.n = (S.phanCong || []).filter(function (x) { return trim(x.hoTen) || trim(x.chucVu); }).length;
    c.cauDao = trim(S.dien.cauDaoTong);
    c.loiChinh = trim(S.thoatNan.loiChinh);
    c.loiPhu = trim(S.thoatNan.loiPhu);
    c.nuoc = trim(S.nuoc);
    c.coNuoc = c.nuoc && !/^không|chưa có/i.test(c.nuoc);
    c.diaChi = trim(S.coSo.diaChi);
    c.ten = trim(S.coSo.ten) || 'cơ sở';
    c.xa = (S.donVi && trim(S.donVi.xa)) || 'xã Bình Mỹ';
    c.dienLuc = (S.donVi && trim(S.donVi.dienLuc)) || 'Điện lực địa phương';
    c.mai = S.ct.mai;
    c.has = function (kind) { return c.areas.some(function (a) { return a.loai === kind; }); };
    c.first = function (kinds) { for (var i = 0; i < kinds.length; i++) for (var j = 0; j < c.areas.length; j++) if (c.areas[j].loai === kinds[i]) return c.areas[j]; return null; };
    c.allF = flags(c.areas.map(function (a) { return a.vd; }).join(' ') + ' ' + S.nguyHiem.xangDau + ' ' + S.nguyHiem.son + ' ' + S.nguyHiem.hoaChat + (c.gasSo ? ' gas' : ''));
    c.oArea = c.first(['o', 'phongnghi']);
    c.treEm = !!S.nguoi.treEm; c.nguoiGia = !!S.nguoi.nguoiGia;
    c.dacBiet = list([c.treEm ? 'trẻ em' : '', c.nguoiGia ? 'người cao tuổi' : '']);
    return c;
  }

  function areaLabel(a) { return a.ten + ' (tầng ' + a.tang + (a.dt ? ', diện tích khoảng ' + fmt(a.dt) + ' m²' : '') + ')'; }

  /* ---------- Đặc điểm nguy hiểm cháy, nổ của từng khu vực ---------- */
  function hazard(a, c) {
    var f = a.f, s = [];
    s.push(cap(a.ten) + ' bố trí tại tầng ' + a.tang + (a.dt ? ', diện tích khoảng ' + fmt(a.dt) + ' m²' : ', ' + CB('diện tích khu vực')) + ', dùng để ' + a.k.use + '. ' +
      (a.vd ? 'Tại khu vực có: ' + a.vd + '.' : CB('hàng hoá, vật dụng, thiết bị tại khu vực') + '.'));
    var chat = [];
    var solid = [f.giay ? 'giấy, bìa carton' : '', f.vai ? 'vải, chăn đệm, rèm' : '', f.go ? 'gỗ, mùn cưa, dăm bào' : ''].filter(Boolean);
    if (solid.length) chat.push('Các chất cháy rắn như ' + list(solid) + ' dễ bắt lửa, cháy lan nhanh theo bề mặt và có thể cháy âm ỉ bên trong khối hàng, dễ bùng cháy trở lại sau khi đã dập.');
    if (f.nhua) chat.push('Vật liệu nhựa, nilon, xốp, mút khi cháy bị nóng chảy, tạo giọt cháy rơi xuống làm cháy lan xuống phía dưới, toả nhiều khói đen đặc và khí độc (CO, HCN, HCl), làm giảm tầm nhìn và gây ngạt nhanh.');
    if (f.gas || a.loai === 'gas') chat.push('Khí đốt hoá lỏng (gas) khi rò rỉ tạo hỗn hợp nổ với không khí; khí gas nặng hơn không khí nên tích tụ sát sàn, góc khuất, gầm kệ; bình gas bị đốt nóng làm tăng áp suất, có thể phụt khí, gây cháy, nổ.');
    if (f.xang || a.loai === 'bomxang') chat.push('Xăng, dầu là chất lỏng dễ cháy; hơi xăng nặng hơn không khí, dễ bắt lửa từ tia lửa điện, tia lửa do ma sát, tĩnh điện; khi cháy, chất lỏng chảy loang làm đám cháy lan rộng và không dùng nước để dập.');
    if (f.dauan) chat.push('Dầu ăn, mỡ khi đun quá nhiệt có thể tự bốc cháy; cháy dầu mỡ không được dùng nước để dập vì gây bắn dầu, bùng lửa.');
    if (f.son) chat.push('Sơn, dung môi, keo bay hơi tạo hơi dễ cháy, có thể bắt lửa từ tia lửa điện hoặc nguồn nhiệt ở khoảng cách xa; khi cháy toả khói độc.');
    if (f.con) chat.push('Cồn, rượu là chất lỏng dễ cháy, ngọn lửa cồn khó quan sát khi trời sáng.');
    if (f.batlua) chat.push('Bật lửa chứa khí hoá lỏng, khi gặp nhiệt có thể nổ, văng lửa làm cháy lan.');
    if (f.pin) chat.push('Pin, ắc quy (đặc biệt là pin lithium) khi bị va đập, sạc quá mức hoặc chập mạch có thể sinh nhiệt, phụt lửa, cháy khó dập và có thể bùng cháy trở lại.');
    if (f.dientu) chat.push('Thiết bị điện hoạt động thường xuyên có thể bị chập mạch, quá tải, tiếp xúc kém tại ổ cắm, phích cắm, phát sinh nhiệt gây cháy vỏ nhựa, dây dẫn và vật liệu xung quanh.');
    if (f.oxy) chat.push('Bình ô xy y tế làm tăng mạnh tốc độ cháy khi có đám cháy ở gần; bình bị đốt nóng có nguy cơ nổ.');
    if (f.hoachat) chat.push('Hoá chất khi cháy có thể sinh khí độc; việc xử lý thực hiện theo hướng dẫn của cơ quan chuyên môn.');
    if (f.may || a.loai === 'sanxuat') chat.push('Máy móc gia công hoạt động sinh nhiệt, tia lửa do ma sát, cắt, mài; bụi gỗ, bụi vải bám trên máy, dây điện là chất cháy dễ bắt lửa.');
    var kind = {
      trungbay: 'Hàng hoá trưng bày trên giá kệ, xếp sát nhau và sát lối đi, mật độ chất cháy lớn; khi cháy, lửa lan theo giá kệ sang các dãy hàng bên cạnh.',
      kho: 'Hàng hoá xếp chồng, mật độ chất cháy lớn, ít người qua lại nên đám cháy khó được phát hiện sớm, nhất là ngoài giờ làm việc.',
      phonghat: 'Phòng hát là không gian kín, cách âm, ít hoặc không có cửa sổ; khi xảy ra cháy, khói và khí độc tích tụ nhanh, người bên trong khó phát hiện sớm do âm thanh lớn, ánh sáng yếu, dễ hoảng loạn.',
      phongnghi: 'Khách lưu trú không thông thuộc lối thoát nạn và có thể đang ngủ khi xảy ra cháy; chăn, đệm, rèm cháy toả nhiều khói.',
      lophoc: 'Phòng học tập trung đông học sinh trong giờ học; học sinh nhỏ tuổi dễ hoảng loạn, cần người hướng dẫn khi thoát nạn.',
      khambenh: 'Người bệnh có thể bị hạn chế khả năng tự di chuyển, cần được hỗ trợ khi thoát nạn.',
      tho: 'Nơi thờ cúng thường xuyên thắp hương, đèn, nến; tàn hương, đèn thờ dùng điện liên tục có thể làm cháy khung gỗ, rèm, giấy vàng mã xung quanh.',
      bep: 'Hoạt động đun nấu sử dụng ngọn lửa trần, nhiệt độ cao; dầu mỡ bám tại khu vực bếp dễ bắt lửa.',
      bepkd: 'Bếp hoạt động liên tục với công suất lớn, dầu mỡ bám tại chụp hút, đường ống hút khói dễ bắt lửa và làm cháy lan theo đường ống.',
      xe: 'Xe máy chứa xăng trong bình nhiên liệu; khi cháy, xăng chảy loang, yên xe, vỏ nhựa cháy toả nhiều khói độc, các xe để sát nhau làm cháy lan nhanh.',
      gas: 'Các bình gas để tập trung với số lượng lớn; khi một bình bị cháy, nhiệt có thể tác động làm các bình xung quanh tăng áp suất, phụt khí, làm đám cháy phát triển mạnh.',
      bomxang: 'Hoạt động nhập hàng, bơm rót và phương tiện ra vào thường xuyên là điều kiện phát sinh hơi xăng và nguồn nhiệt.',
      anuong: 'Khu phục vụ tập trung đông khách vào giờ cao điểm, khách không thông thuộc lối thoát nạn.',
      letan: 'Quầy lễ tân là nơi bố trí nhiều thiết bị điện hoạt động liên tục.',
      dien: 'Thiết bị điện, dây dẫn có thể quá tải, chập mạch gây cháy.'
    }[a.loai];
    if (kind) chat.push(kind);
    if (a.loai === 'o' || a.loai === 'phongnghi') {
      if (c.nguLai) chat.push('Khu vực có khoảng ' + n2(c.nguLai) + ' người ngủ lại ban đêm' + (c.dacBiet ? ', trong đó có ' + c.dacBiet : '') + '; khi cháy xảy ra vào ban đêm, người ngủ phát hiện chậm, khả năng bị ngạt khói cao.');
      else if (c.nguLai == null) chat.push(CB('số người ngủ lại ban đêm'));
    }
    if (a.loai === 'xe' && c.xeDien) chat.push('Có ' + n2(c.xeDien) + ' xe điện; pin xe điện khi sạc có nguy cơ chập, cháy, nhất là khi sạc qua đêm không có người trông coi.');
    s.push(chat.join(' '));
    // Khói, khí độc và cháy lan
    var lan = [];
    var same = c.areas.filter(function (b) { return b !== a && b.tang === a.tang; }).map(function (b) { return nm(b.ten); });
    if (same.length) lan.push('Đám cháy có thể lan sang ' + list(same) + ' cùng tầng');
    if (c.soTang > 1 && a.tang < c.soTang) {
      var up = c.areas.filter(function (b) { return b.tang > a.tang; }).map(function (b) { return nm(b.ten); });
      lan.push('khói, khí nóng theo cầu thang' + (trim(c.S.ct.cauThang) ? ' (' + trim(c.S.ct.cauThang) + ')' : '') + ' lan lên các tầng trên' + (up.length ? ', ảnh hưởng trực tiếp đến ' + list(up) : ''));
    }
    if (c.mai === 'ton' && (!c.soTang || a.tang >= c.soTang)) lan.push('mái lợp tôn hấp thụ nhiệt, làm nhiệt độ khu vực tăng nhanh' + (c.S.ct.tranGia ? '' : ', không có trần ngăn nên khói, nhiệt lan theo khoảng trống dưới mái'));
    if (c.S.ct.tranGia) lan.push('trần giả bằng vật liệu dễ cháy có thể bị cháy, sụt, rơi xuống');
    if (trim(c.S.lienKe)) lan.push('nhiệt và khói có thể ảnh hưởng đến công trình liền kề (' + trim(c.S.lienKe) + ')');
    if (lan.length) s.push(cap(lan.join('; ')) + '.');
    return s.join(' ');
  }

  function groupContent(g, c) {
    var as = c.areas.filter(function (a) { return a.k.g === g; });
    if (!as.length) return null;
    var tong = as.reduce(function (t, a) { return t + (a.dt || 0); }, 0);
    var quyMo = 'Gồm ' + n2(as.length) + ' khu vực: ' + as.map(areaLabel).join('; ') + '.' + (tong ? ' Tổng diện tích khoảng ' + fmt(tong) + ' m².' : '') +
      ' Công trình ' + (c.soTang ? n2(c.soTang) + ' tầng' : CB('số tầng')) + (trim(c.S.ct.ketCau) ? ', ' + nm(c.S.ct.ketCau) : ', ' + CB('kết cấu tường, sàn')) +
      '; mái ' + ({ betong: 'bê tông cốt thép', ton: 'lợp tôn', ngoi: 'lợp ngói', khac: trim(c.S.ct.maiKhac) || 'khác' }[c.mai] || CB('loại mái')) + '.';
    var dacDiem = as.map(function (a) { return hazard(a, c); }).join('\n');
    var nn = heatSources(as, c);
    return { quyMo: quyMo, dacDiem: dacDiem, nguonNhiet: nn };
  }

  function heatSources(as, c) {
    var S = c.S, out = [];
    var kinds = as.map(function (a) { return a.loai; });
    var tb = as.filter(function (a) { return a.f.dientu; }).map(function (a) { return nm(a.ten); });
    out.push('- Hệ thống điện chiếu sáng, ổ cắm, dây dẫn và thiết bị điện tại ' + list(as.map(function (a) { return nm(a.ten); })) + (trim(S.dien.thietBi) ? ' (' + trim(S.dien.thietBi) + ')' : '') + ': chập mạch, quá tải, tiếp xúc kém.');
    if (tb.length && kinds.indexOf('trungbay') >= 0) out.push('- Thiết bị điện hoạt động liên tục (tủ mát, tủ đông, quạt, thiết bị trưng bày) tại khu vực bán hàng.');
    if (kinds.indexOf('bep') >= 0 || kinds.indexOf('bepkd') >= 0) out.push('- Ngọn lửa trần, nhiệt của bếp ' + ({ gas: 'gas', dien: 'điện', than: 'than, củi' }[S.sinhHoat.bep] || '') + ' khi đun nấu' + (trim(S.sinhHoat.bepViTri) ? ' tại ' + trim(S.sinhHoat.bepViTri) : '') + '.');
    if (kinds.indexOf('tho') >= 0 || (trim(S.sinhHoat.thoCung) && kinds.indexOf('o') >= 0)) out.push('- Hương, nến, đèn thờ' + (trim(S.sinhHoat.thoCung) ? ' tại ' + trim(S.sinhHoat.thoCung) : '') + '; đốt vàng mã.');
    if (kinds.indexOf('gas') >= 0) out.push('- Tia lửa điện khi bật, tắt công tắc, cầu dao, thiết bị điện trong điều kiện có khí gas rò rỉ; ngọn lửa khi thử bếp, thử van cho khách.');
    if (kinds.indexOf('bomxang') >= 0) out.push('- Tia lửa điện từ thiết bị điện tại cột bơm, tĩnh điện khi bơm rót, nhập hàng; động cơ phương tiện, tàn thuốc của khách vào đổ xăng.');
    if (kinds.indexOf('sanxuat') >= 0) out.push('- Nhiệt, tia lửa do ma sát, cắt, mài, hàn của máy móc gia công; động cơ máy hoạt động quá tải.');
    if (kinds.indexOf('phonghat') >= 0) out.push('- Dàn âm thanh, âm ly, đèn trang trí, điều hoà hoạt động liên tục nhiều giờ; tàn thuốc lá của khách.');
    if (kinds.indexOf('phongnghi') >= 0) out.push('- Điều hoà, bình nóng lạnh, thiết bị sạc của khách; tàn thuốc lá của khách lưu trú.');
    if (kinds.indexOf('anuong') >= 0) out.push('- Bếp lẩu, bếp nướng, bếp cồn phục vụ tại bàn (nếu có); tàn thuốc lá của khách.');
    if (kinds.indexOf('xe') >= 0 || (kinds.indexOf('o') >= 0 && (c.xeMay || c.xeDien) && !c.has('xe'))) {
      if (c.xeMay || c.xeDien || kinds.indexOf('xe') >= 0) out.push('- Động cơ xe còn nóng sau khi vận hành' + (c.xeDien ? '; sạc xe điện' + (trim(S.sinhHoat.sacViTri) ? ' tại ' + trim(S.sinhHoat.sacViTri) : '') : '') + '.');
    }
    if (kinds.indexOf('khambenh') >= 0) out.push('- Thiết bị y tế dùng điện, máy hấp sấy dụng cụ.');
    if (kinds.indexOf('o') >= 0) out.push('- Thiết bị điện sinh hoạt (quạt, điều hoà, bình nóng lạnh, sạc điện thoại); hút thuốc trong phòng ngủ.');
    return out.join('\n');
  }

  /* ---------- Những vấn đề cần lưu ý ---------- */
  function notes(c) {
    var F = c.allF, ky = [], khoi = [], kho = [], no = [];
    ky.push('Thiết bị điện, dây dẫn đang có điện: không phun nước khi chưa cắt điện');
    if (F.xang) ky.push('xăng, dầu: không dùng nước để dập');
    if (F.dauan || c.has('bep') || c.has('bepkd')) ky.push('dầu ăn, mỡ tại khu vực bếp: không dùng nước để dập chảo dầu đang cháy');
    if (F.son) ky.push('sơn, dung môi: không dùng nước để dập');
    if (F.pin || c.xeDien) ky.push('pin, ắc quy' + (c.xeDien ? ', pin xe điện' : '') + ': cần cắt nguồn sạc, dùng nước làm mát với khối lượng lớn từ khoảng cách an toàn theo hướng dẫn của lực lượng chuyên nghiệp');
    if (F.hoachat) ky.push('hoá chất: xử lý theo hướng dẫn của cơ quan chuyên môn');
    c.areas.forEach(function (a) { if (a.f.nhua || a.loai === 'phonghat' || a.loai === 'kho') khoi.push(nm(a.ten) + (a.f.nhua ? ' (nhựa, nilon, xốp, mút)' : '')); });
    if (c.soTang > 1) khoi.push('buồng cầu thang (khói lan theo cầu thang lên các tầng trên)');
    if (c.has('phonghat')) kho.push('phòng hát kín, cách âm, ít cửa sổ, khách có thể chưa phát hiện đám cháy');
    if (c.nguLai && c.oArea && c.oArea.tang > 1) kho.push(oTen(c.oArea) + ' có người ngủ ban đêm' + (c.dacBiet ? ', có ' + c.dacBiet : ''));
    if (c.S.thoatNan.songSat) kho.push('cửa sổ, ban công có song sắt, khung bảo vệ cố định');
    if (c.S.thoatNan.cuaCuon) kho.push('cửa cuốn khi mất điện phải mở bằng tay');
    if (c.soLoi === 1 && c.soTang > 1) kho.push('cơ sở chỉ có 01 lối thoát nạn' + (c.loiChinh ? ' (' + c.loiChinh + ')' : ''));
    if (c.S.xeCCTiepCan === false) kho.push('xe chữa cháy khó tiếp cận sát cơ sở (' + (trim(c.S.giaoThong) || 'đường hẹp') + ')');
    if (c.gasSo || F.gas) no.push('khu vực để bình gas' + (c.gasSo ? ' (' + n2(c.gasSo) + ' bình' + (trim(c.S.nguyHiem.gasViTri) ? ', tại ' + trim(c.S.nguyHiem.gasViTri) : '') + ')' : '') + ': khi rò rỉ có thể hình thành hỗn hợp nổ');
    if (F.xang || c.has('bomxang')) no.push('khu vực bể chứa, cột bơm, nơi chứa xăng dầu: hơi xăng có thể hình thành hỗn hợp nổ');
    if (F.son) no.push('nơi để sơn, dung môi: hơi dung môi tích tụ trong không gian kín');
    if (F.oxy) no.push('nơi để bình ô xy y tế');
    if (c.has('sanxuat') && c.areas.some(function (a) { return a.f.go; })) no.push('khu vực gia công phát sinh bụi gỗ mịn tích tụ');
    return {
      KyNuoc: cap(ky.join('; ')) + '.',
      KhoiDoc: khoi.length ? cap(list(khoi)) + '.' : 'Chưa ghi nhận qua khảo sát khu vực đặc biệt dễ sinh khói, khí độc ngoài các khu vực có chất cháy nêu trên.',
      KhoTiepCan: kho.length ? cap(kho.join('; ')) + '.' : 'Chưa ghi nhận qua khảo sát.',
      NguyCoNo: no.length ? cap(no.join('; ')) + '.' : 'Chưa ghi nhận qua khảo sát khu vực có nguy cơ hình thành môi trường nguy hiểm về nổ.'
    };
  }

  /* ---------- Tình huống cháy ---------- */
  function pickArea(c, kinds) { return c.first(kinds) || c.areas[0] || { ten: 'khu vực kinh doanh', loai: 'khac', tang: 1, dt: null, vd: '', k: KIND.khac, f: flags('') }; }

  function scenarioSpec(code, c) {
    var a, S = c.S;
    switch (code) {
      case 'dien': a = pickArea(c, ['trungbay', 'phonghat', 'lophoc', 'khambenh', 'vanphong', 'letan', 'kho', 'anuong', 'sanxuat']);
        return { a: a, gio: c.P === PROFILE.truong ? '09 giờ 30 phút' : '14 giờ 30 phút', dem: false, src: 'dien',
          nn: 'do chập điện tại ổ cắm, dây dẫn cấp điện cho ' + (a.f.dientu ? 'thiết bị điện' : 'thiết bị chiếu sáng') + ' tại ' + nm(a.ten) + ', phát sinh tia lửa và nhiệt',
          db: 'tia lửa điện làm cháy lớp vỏ dây dẫn, sau đó bắt sang ' + (a.vd ? 'hàng hoá, vật dụng gần nhất' : 'vật liệu dễ cháy') + ' ở xung quanh; đám cháy phát triển theo chiều cao và theo giá kệ, toả khói đen', dt0: 4 };
      case 'phonghat': a = pickArea(c, ['phonghat']);
        return { a: a, gio: '21 giờ 00 phút', dem: false, src: 'dien', evening: true,
          nn: 'do chập điện tại thiết bị âm thanh, đèn trang trí trong phòng hát hoạt động liên tục nhiều giờ',
          db: 'tia lửa điện làm cháy vật liệu tiêu âm, rèm, ghế sofa; khói đen, khí độc tích tụ nhanh trong phòng kín và lan ra hành lang khi cửa phòng mở', dt0: 3 };
      case 'bep': a = pickArea(c, ['bepkd', 'bep']);
        return { a: a, gio: '11 giờ 00 phút', dem: false, src: 'bep',
          nn: 'do chảo dầu đun quá nhiệt trong lúc chế biến món ăn tự bốc cháy, ngọn lửa bắt lên chụp hút khói bám dầu mỡ',
          db: 'lửa từ chảo dầu bùng lên chụp hút, cháy theo đường ống hút khói, đe dọa bình gas và dây dẫn gas cấp cho bếp', dt0: 2 };
      case 'gasRo': a = pickArea(c, ['gas']);
        return { a: a, gio: '15 giờ 00 phút', dem: false, src: 'gas',
          nn: 'do van bình gas bị hở trong lúc kiểm tra, thay van cho khách, khí gas rò rỉ gặp tia lửa điện khi bật công tắc quạt gây cháy tại miệng van',
          db: 'ngọn lửa phụt mạnh tại miệng van bình gas, bức xạ nhiệt tác động vào các bình gas đặt xung quanh và hàng hoá dễ cháy (vỏ hộp bếp gas, bao bì)', dt0: 2 };
      case 'xangBom': a = pickArea(c, ['bomxang']);
        return { a: a, gio: '16 giờ 00 phút', dem: false, src: 'xang',
          nn: 'do khách đổ xăng không tắt máy, xăng tràn khi bơm rót gặp nhiệt của động cơ, ống xả gây cháy tại khu vực cột bơm',
          db: 'xăng tràn bốc cháy trên mặt sàn, lửa bắt sang xe máy của khách và lan về phía cột bơm', dt0: 3 };
      case 'xuong': a = pickArea(c, ['sanxuat']);
        return { a: a, gio: '14 giờ 00 phút', dem: false, src: 'xuong',
          nn: 'do tia lửa phát sinh khi cắt, mài hoặc động cơ máy quá nhiệt, bắt cháy vào bụi gỗ, mùn cưa tích tụ quanh máy',
          db: 'lửa cháy trong lớp mùn cưa, bụi gỗ rồi lan sang nguyên liệu, sản phẩm để gần máy', dt0: 4 };
      case 'kho': a = pickArea(c, ['kho']);
        if (!c.has('kho')) return scenarioSpec('trungbayDem', c);
        return { a: a, gio: c.nguLai ? '01 giờ 30 phút' : '02 giờ 00 phút', dem: true, src: 'dien',
          nn: 'do chập điện hệ thống chiếu sáng, dây dẫn trong kho, phát sinh tia lửa và nhiệt',
          db: 'tia lửa điện làm cháy bao bì, hàng hoá xếp gần dây dẫn, đèn chiếu sáng; do ngoài giờ hoạt động, không có người tại khu vực nên đám cháy không được phát hiện sớm, phát triển âm ỉ rồi bùng lên, khói lan ra các khu vực xung quanh', dt0: 6 };
      case 'trungbayDem': a = pickArea(c, ['trungbay', 'anuong', 'letan', 'phonghat', 'vanphong', 'khambenh', 'lophoc']);
        return { a: a, gio: '01 giờ 30 phút', dem: true, src: 'dien',
          nn: 'do chập điện tại ổ cắm, dây dẫn, thiết bị điện còn cắm điện trong đêm' + (trim(c.S.dien.thietBi) ? ' (' + trim(c.S.dien.thietBi) + ')' : '') + ' tại ' + nm(a.ten),
          db: 'đám cháy phát triển trong lúc không có người tại khu vực' + (c.soTang > 1 && a.tang < c.soTang ? ', khói, khí nóng lan nhanh lên các tầng trên' : ', khói, khí nóng lan ra toàn bộ cơ sở'), dt0: 6 };
      case 'dienDem': a = pickArea(c, ['vanphong', 'letan', 'trungbay', 'kho']);
        return { a: a, gio: '23 giờ 00 phút', dem: true, src: 'dien',
          nn: 'do chập điện tại ổ cắm, thiết bị điện trong ' + nm(a.ten), db: 'tia lửa điện làm cháy giấy tờ, đồ dùng bằng nhựa, can dầu nhớt để trong phòng; khói lan ra khu vực xung quanh', dt0: 3 };
      case 'sacXe': a = pickArea(c, ['xe']);
        if (!c.has('xe')) a = { ten: trim(S.sinhHoat.sacViTri) || 'nơi để, sạc xe điện', loai: 'xe', tang: 1, dt: null, vd: 'xe máy, xe điện', k: KIND.xe, f: flags('xe máy xe điện pin nhựa') };
        return { a: a, gio: '01 giờ 30 phút', dem: true, src: 'sac',
          nn: 'do pin xe điện bị chập, quá nhiệt trong lúc sạc qua đêm' + (trim(S.sinhHoat.sacViTri) ? ' tại ' + trim(S.sinhHoat.sacViTri) : ''),
          db: 'pin xe điện phụt lửa, làm cháy vỏ nhựa, yên xe và các xe máy để bên cạnh; xăng trong bình nhiên liệu xe máy bị đốt nóng làm đám cháy phát triển nhanh, khói đen, khí độc lan theo cầu thang lên các tầng trên', dt0: 4 };
      case 'phongnghi': a = pickArea(c, ['phongnghi']);
        return { a: a, gio: '02 giờ 00 phút', dem: true, src: 'thuoc',
          nn: 'do khách lưu trú hút thuốc lá, tàn thuốc rơi xuống đệm, chăn rồi ngủ quên',
          db: 'lửa cháy âm ỉ trong đệm, chăn rồi bùng lên cháy rèm cửa, đồ gỗ; khói lan ra hành lang và các phòng bên cạnh', dt0: 4 };
    }
    return scenarioSpec('dien', c);
  }

  function chooseScenarios(c) {
    var t1 = c.P.th1, t2 = c.P.th2;
    if (t1 === 'phonghat' && !c.has('phonghat')) t1 = 'dien';
    if (t1 === 'bep' && !c.has('bep') && !c.has('bepkd')) t1 = 'dien';
    if (t1 === 'gasRo' && !c.has('gas')) t1 = 'dien';
    if (t1 === 'xangBom' && !c.has('bomxang')) t1 = 'dien';
    if (t1 === 'xuong' && !c.has('sanxuat')) t1 = 'dien';
    if (t2 === 'phongnghi' && !c.has('phongnghi')) t2 = 'kho';
    // Có người ngủ lại thì bắt buộc tình huống ban đêm; ưu tiên sạc xe điện
    if (c.nguLai) {
      if (c.xeDien && trim(c.S.sinhHoat.sacViTri) && t2 !== 'phongnghi') t2 = 'sacXe';
      var spec2 = scenarioSpec(t2, c);
      if (!spec2.dem) t2 = c.has('kho') ? 'kho' : 'trungbayDem';
    }
    var s1 = scenarioSpec(t1, c), s2 = scenarioSpec(t2, c);
    if (s2.a === s1.a && s2.src === s1.src) s2 = scenarioSpec(c.has('kho') && s1.a.loai !== 'kho' ? 'kho' : 'trungbayDem', c);
    return [s1, s2];
  }

  function peopleAt(sp, c) {
    if (sp.dem) {
      if (c.P === PROFILE.nhanghi) return { n: null, txt: 'Thời điểm xảy ra cháy có ' + (c.khach ? 'khoảng ' + n2(c.khach) + ' khách lưu trú' : CB('số khách lưu trú lúc đông nhất')) + ' đang ngủ tại các phòng nghỉ' + (c.nguLai ? ' và ' + n2(c.nguLai) + ' người (chủ cơ sở, nhân viên) ngủ lại tại cơ sở' : '') + '.' };
      if (c.nguLai) return { n: c.nguLai, txt: 'Thời điểm xảy ra cháy có ' + n2(c.nguLai) + ' người đang ngủ tại ' + (c.oArea ? oTen(c.oArea) : 'cơ sở') + (c.dacBiet ? ', trong đó có ' + c.dacBiet : '') + '.' };
      if (c.nguLai === 0) return { n: 0, txt: 'Thời điểm xảy ra cháy là ngoài giờ hoạt động, theo kết quả khảo sát không có người ngủ lại tại cơ sở; đám cháy được người dân xung quanh phát hiện khi khói bốc ra ngoài.' };
      return { n: null, txt: CB('số người ngủ lại ban đêm') };
    }
    var t = 'Thời điểm xảy ra cháy có ' + (c.lamViec ? 'khoảng ' + n2(c.lamViec) + ' ' + c.P.staff : CB('số người làm việc')) + (/làm việc$/.test(c.P.staff) ? ' có mặt' : ' đang làm việc');
    if (c.khach) t += sp.evening ? ' và khoảng ' + n2(c.khach) + ' ' + c.P.khach + ' tại các phòng' : ' và có thể có ' + c.P.khach + ' (lúc đông nhất khoảng ' + n2(c.khach) + ' người)';
    if (c.nguLai && c.oArea && c.oArea.tang > 1 && (c.treEm || c.nguoiGia)) t += '; tại ' + nm(c.oArea.ten) + ' có thể có ' + c.dacBiet;
    return { n: c.lamViec, txt: t + '.' };
  }

  function onRoute(sp, c) {
    if (!(c.soTang > 1 && (c.soLoi == null || c.soLoi <= 1) && sp.a.tang < c.soTang)) return false;
    if (sp.a.tang > 1) return true; // cầu thang duy nhất đi qua tầng đang cháy
    return ['trungbay', 'kho', 'xe', 'gas', 'letan', 'anuong', 'phonghat', 'bomxang', 'vanphong', 'bep', 'sanxuat'].indexOf(sp.a.loai) >= 0;
  }

  function routeText(sp, c) {
    var main = c.loiChinh || 'lối thoát nạn chính ' + CB('mô tả lối thoát nạn');
    if (!onRoute(sp, c)) return 'thoát ra ngoài qua ' + main + ', không đi về phía khu vực cháy';
    if (sp.a.tang > 1) return 'người ở tầng ' + sp.a.tang + ' và các tầng dưới thoát ngay xuống qua ' + main + '; người ở các tầng trên chỉ đi xuống khi buồng thang chưa có khói' + (c.loiPhu ? ', nếu buồng thang có khói thì thoát qua ' + c.loiPhu : '; nếu buồng thang có khói thì không đi xuống, vào phòng xa đám cháy, đóng kín cửa, chèn khe cửa bằng khăn ướt, ra cửa sổ, ban công báo hiệu và gọi 114 thông báo vị trí để được cứu');
    if (c.loiPhu) return 'người ở tầng 1 thoát ngay ra ngoài khi khói chưa lan; người ở các tầng trên không đi xuống qua khu vực cháy mà thoát qua ' + c.loiPhu;
    return 'người ở tầng 1 thoát ngay ra ngoài qua ' + main + ' khi khói chưa lan; người ở các tầng trên không đi xuống qua khu vực cháy, vào phòng xa đám cháy, đóng kín cửa, chèn khe cửa bằng khăn ướt, ra ban công hoặc cửa sổ báo hiệu và gọi 114 thông báo vị trí để được cứu';
  }

  function dt0(sp) {
    var d = sp.dt0;
    if (sp.a.dt && sp.a.dt < d * 2) d = Math.max(1, Math.round(sp.a.dt / 3));
    return d;
  }

  function giaDinh(sp, c, idx) {
    var a = sp.a, ppl = peopleAt(sp, c), out = [];
    out.push('Khoảng ' + sp.gio + ' (giả định), tại ' + areaLabel(a) + ' của ' + c.ten + ' xảy ra cháy. Nguyên nhân giả định: ' + sp.nn + '.');
    var chat = a.vd ? 'chất cháy chủ yếu là ' + a.vd : 'chất cháy ' + CB('hàng hoá, vật dụng tại khu vực');
    var dacDiem = [];
    if (a.f.nhua || sp.src === 'sac') dacDiem.push('toả nhiều khói đen, khí độc');
    if (a.f.giay || a.f.vai || a.f.go) dacDiem.push('cháy âm ỉ, dễ bùng cháy trở lại');
    if (sp.src === 'gas') dacDiem.push('ngọn lửa phụt mạnh, nhiệt bức xạ lớn, nguy cơ nổ bình gas khi bị đốt nóng');
    if (sp.src === 'xang') dacDiem.push('cháy chất lỏng loang rộng, nhiệt lớn');
    if (sp.src === 'bep') dacDiem.push('cháy dầu mỡ, không dập được bằng nước');
    out.push('Diễn biến: ' + sp.db + '. Đặc điểm đám cháy: ' + chat + (dacDiem.length ? '; đám cháy ' + list(dacDiem) : '') + '; nhiệt độ khu vực cháy tăng nhanh, tầm nhìn giảm do khói.');
    var lan = [];
    var same = c.areas.filter(function (b) { return b !== a && b.tang === a.tang; }).map(function (b) { return nm(b.ten); });
    if (same.length) lan.push('lan sang ' + list(same));
    if (c.soTang > 1 && a.tang < c.soTang) lan.push('làm khói, khí nóng theo cầu thang lan lên các tầng trên');
    if (trim(c.S.lienKe)) lan.push('ảnh hưởng đến công trình liền kề (' + trim(c.S.lienKe) + ')');
    out.push('Khả năng cháy lan: nếu không được xử lý kịp thời, đám cháy có thể ' + (lan.length ? list(lan) : 'lan ra toàn bộ ' + nm(a.ten)) + '.');
    var ppx = ppl.txt;
    if (onRoute(sp, c)) ppx += ' Theo kết quả khảo sát, cơ sở có ' + (c.soLoi ? n2(c.soLoi) : CB('số')) + ' lối thoát nạn' + (c.loiChinh ? ' (' + c.loiChinh + ')' : '') + (sp.a.tang > 1 ? ', cầu thang thoát nạn đi qua tầng ' + sp.a.tang + ' đang cháy, khói có thể lan vào buồng thang; ' : ', lối thoát nạn ở tầng 1 gần khu vực đang cháy, có thể bị khói, lửa chặn; ') + (c.loiPhu ? 'người ở tầng trên có thể thoát qua ' + c.loiPhu + '.' : 'người ở các tầng trên có nguy cơ bị mắc kẹt do không thể đi xuống qua khu vực cháy.');
    else ppx += ' Lối thoát nạn' + (c.loiChinh ? ' (' + c.loiChinh + ')' : '') + ' không đi qua khu vực cháy, người trong cơ sở có khả năng tự thoát nạn nếu được báo động sớm.';
    out.push('Tình hình người: ' + ppx);
    var d = dt0(sp);
    var nguy = [];
    if (a.f.nhua || sp.src === 'sac' || a.loai === 'phonghat') nguy.push('ngạt khói, nhiễm độc khí CO');
    nguy.push('bỏng do nhiệt');
    if (sp.src === 'gas' || c.allF.gas) nguy.push('nổ bình gas');
    if (sp.src === 'xang') nguy.push('cháy lan theo xăng tràn, nổ do hơi xăng');
    if (sp.src === 'dien' || sp.src === 'sac') nguy.push('điện giật khi tiếp cận, chữa cháy lúc chưa cắt điện');
    if (onRoute(sp, c)) nguy.push('người ở tầng trên bị khói bao vây, mắc kẹt');
    out.push('Diện tích cháy ban đầu khoảng ' + d + ' m²' + (a.dt ? ' (trong tổng diện tích khu vực khoảng ' + fmt(a.dt) + ' m²)' : '') + '. Các mối nguy hiểm chính: ' + list(nguy) + '.');
    var nd;
    if (!c.binhSo) nd = 'Cơ sở chưa có bình chữa cháy xách tay theo kết quả khảo sát, lực lượng tại chỗ không có phương tiện để dập cháy ban đầu; phải ưu tiên báo cháy, cắt điện, tổ chức thoát nạn và chờ lực lượng Cảnh sát PCCC và CNCH.';
    else if (sp.src === 'gas') nd = 'Nếu khóa được van bình gas ngay khi đám cháy còn nhỏ, lực lượng tại chỗ có khả năng xử lý; nếu không tiếp cận được van, lửa bao trùm nhiều bình hoặc bình bị đốt nóng thì vượt quá khả năng của lực lượng tại chỗ, phải sơ tán người ra xa và chờ lực lượng Cảnh sát PCCC và CNCH.';
    else nd = 'Nếu phát hiện sớm khi diện tích cháy còn nhỏ, lực lượng tại chỗ có khả năng dập tắt đám cháy bằng ' + c.binhNgan + '; khi đám cháy đã lan rộng, nhiều khói, nhiệt thì vượt quá khả năng của bình chữa cháy xách tay, phải ưu tiên tổ chức thoát nạn và chờ lực lượng Cảnh sát PCCC và CNCH.';
    if (onRoute(sp, c) && !c.loiPhu) nd += ' Việc cứu người ở các tầng trên phụ thuộc vào lực lượng Cảnh sát PCCC và CNCH.';
    out.push('Nhận định: ' + nd);
    return out.join('\n');
  }

  function tasks(sp, c) {
    var a = sp.a, S = c.S, r = {};
    var who = sp.dem ? c.P.night : c.P.staff;
    var slOne = function (vai) { return '01 người (' + vai + '; trường hợp không có, người chỉ huy trực tiếp đảm nhiệm)'; };
    var chiHuy = c.n ? 'Người được phân công thực hiện nhiệm vụ PCCC và CNCH của cơ sở' : 'Chủ cơ sở ' + CB('người được phân công');
    var rt = routeText(sp, c);
    r.ChiHuy = [
      '+ ' + chiHuy + ' trực tiếp chỉ huy chữa cháy tại chỗ; trường hợp vắng mặt thì người có mặt thông thạo cơ sở nhất đảm nhiệm.',
      '+ Nhanh chóng nắm tình hình: vị trí cháy, chất cháy, số người còn ở bên trong' + (sp.dem && c.nguLai ? ', đặc biệt là người đang ngủ' + (c.oArea ? ' tại ' + nm(c.oArea.ten) : '') : '') + '.',
      '+ Phân công người có mặt báo cháy, cắt điện, hướng dẫn thoát nạn và sử dụng phương tiện tại chỗ dập cháy.',
      '+ Quyết định hướng thoát nạn: ' + rt + '.',
      '+ Quyết định dừng chữa cháy, rút ra ngoài khi đám cháy lan rộng, khói dày, nhiệt lớn hoặc không còn đường rút lui an toàn.',
      '+ Khi lực lượng Cảnh sát PCCC và CNCH đến, báo cáo vị trí cháy, chất cháy, người còn bên trong (nếu có), vị trí cầu dao tổng' + (c.gasSo || c.allF.gas ? ', vị trí bình gas' : '') + ' và chấp hành mệnh lệnh của người chỉ huy chữa cháy.',
      '+ Tổ chức bảo vệ hiện trường, phối hợp khắc phục hậu quả sau khi đám cháy được dập tắt.'
    ].join('\n');
    r.SL_TT = slOne(who + ' có mặt');
    var cauDaoTrongKhuCay = c.cauDao && a.ten && lc(c.cauDao).indexOf(lc(a.ten).split(' ').slice(0, 2).join(' ')) >= 0;
    r.ThongTin = [
      '+ Hô hoán, báo động cho mọi người trong cơ sở và người dân xung quanh biết' + (sp.dem ? ', đánh thức người đang ngủ' : '') + (a.loai === 'phonghat' ? ', bật đèn sáng, tắt nhạc tại các phòng hát' : '') + '.',
      '+ Gọi 114 báo cháy, nói rõ: địa chỉ ' + (c.diaChi || CB('địa chỉ cơ sở')) + '; vị trí cháy tại ' + nm(a.ten) + '; chất cháy chính; số người còn ở bên trong. Gọi 115 khi có người bị thương, bị ngạt.',
      '+ Báo Công an ' + c.xa + ', chính quyền địa phương; báo ' + c.dienLuc + ' khi cần cắt điện từ lưới.',
      '+ Cắt điện tại cầu dao tổng' + (c.cauDao ? ' (' + c.cauDao + ')' : ' ' + CB('vị trí cầu dao tổng')) + ' khi tiếp cận được an toàn' + (cauDaoTrongKhuCay ? '; cầu dao nằm trong khu vực cháy thì không tiếp cận, đề nghị điện lực cắt điện từ nguồn' : '') + '.'
    ].join('\n');
    r.SL_CN = slOne(who + ' có mặt');
    var cn = [];
    cn.push(/^người/.test(rt) ? '+ Hướng dẫn thoát nạn: ' + rt + '.' : '+ Hướng dẫn mọi người ' + rt + '.');
    if (c.dacBiet) cn.push('+ Ưu tiên hỗ trợ ' + c.dacBiet + ' thoát nạn trước.');
    if (a.loai === 'phonghat') cn.push('+ Kiểm tra lần lượt từng phòng hát, mở cửa thông báo và dẫn khách ra ngoài; kiểm tra nhà vệ sinh trong phòng.');
    if (a.loai === 'phongnghi' || c.P === PROFILE.nhanghi) cn.push('+ Gõ cửa từng phòng nghỉ, đối chiếu sổ khách lưu trú để xác định số khách và phòng đang có người.');
    if (a.loai === 'lophoc' || c.P === PROFILE.truong) cn.push('+ Giáo viên đứng lớp tổ chức cho học sinh ra khỏi phòng theo hàng, không chen lấn, điểm danh tại nơi tập trung an toàn.');
    cn.push('+ Khi đường thoát có khói: cúi thấp người, dùng khăn ướt che mũi miệng; nếu khói dày không đi qua được thì quay lại phòng xa đám cháy, đóng kín cửa, chèn khe cửa, ra ban công hoặc cửa sổ báo hiệu và gọi 114 thông báo vị trí.');
    cn.push('+ Kiểm đếm số người đã ra ngoài, báo ngay cho người chỉ huy và lực lượng Cảnh sát PCCC và CNCH nếu còn người bên trong.');
    cn.push('+ Đưa người bị ngạt khói, bị bỏng ra nơi thoáng khí, sơ cứu ban đầu và gọi 115. Người đã ra ngoài không quay lại khu vực cháy để lấy tài sản.');
    r.CuuNan = cn.join('\n');
    r.SL_TS = slOne(who + ' hoặc người dân xung quanh hỗ trợ');
    var ts = ['+ Chỉ di chuyển tài sản khi đã bảo đảm an toàn về người và khu vực chưa bị khói, nhiệt đe dọa.'];
    if (c.gasSo || c.allF.gas) ts.push('+ Nếu tiếp cận được an toàn, khóa van và đưa các bình gas chưa bị tác động nhiệt ra xa khu vực cháy, để nơi thoáng.');
    ts.push('+ Di chuyển hàng hoá, vật dụng dễ cháy ở gần đám cháy ra xa để tạo khoảng cách chống cháy lan' + (c.xeMay ? '; dắt xe máy ra ngoài nếu còn an toàn' : '') + '.');
    ts.push('+ Đón, hướng dẫn xe chữa cháy vào ' + (trim(S.giaoThong) ? trim(S.giaoThong) : 'cơ sở ' + CB('đường giao thông, vị trí đỗ xe chữa cháy')) + '; chỉ vị trí nguồn nước' + (c.coNuoc ? ' (' + c.nuoc + ')' : ' gần nhất') + '.');
    r.TaiSan = ts.join('\n');
    r.SL_CC = c.n >= 2 ? '02 người (người được phân công và ' + who + ' có mặt)' : slOne('người được phân công hoặc ' + who + ' có mặt');
    var cc = [];
    var pt = c.binhText || 'phương tiện chữa cháy tại chỗ ' + CB('bình chữa cháy xách tay hiện có');
    if (sp.src === 'gas') {
      cc.push('+ Không dập tắt ngọn lửa tại miệng van khi chưa khóa được van. Dùng khăn ướt quấn tay, tiếp cận từ phía an toàn, khóa van bình gas để ngọn lửa tự tắt.');
      cc.push('+ Dùng ' + pt + ' dập các đám cháy hàng hoá xung quanh; dùng nước (nếu có) phun làm mát các bình gas lân cận từ khoảng cách an toàn.');
      cc.push('+ Không bật, tắt thiết bị điện tại khu vực có khí gas; khi không khóa được van hoặc lửa bao trùm nhiều bình thì dừng chữa cháy, sơ tán mọi người ra xa.');
    } else if (sp.src === 'xang') {
      cc.push('+ Dừng ngay việc bơm rót, ngắt điện cột bơm bằng nút dừng khẩn cấp hoặc cầu dao.');
      cc.push('+ Dùng ' + pt + ', cát, chăn chiên phủ lên đám cháy xăng tràn; không dùng nước để dập xăng đang cháy.');
      cc.push('+ Đóng nắp các họng nhập, ngăn không cho xăng cháy chảy loang về phía bể chứa, cống thoát nước.');
    } else if (sp.src === 'bep') {
      cc.push('+ Tắt bếp, khóa van bình gas cấp cho bếp khi tiếp cận được an toàn.');
      cc.push('+ Dùng nắp vung, chăn chiên hoặc ' + (c.binhBot ? 'bình bột' : 'bình chữa cháy hiện có') + ' phủ kín chảo dầu đang cháy; tuyệt đối không dùng nước dập chảo dầu.');
      cc.push('+ Tắt quạt hút khói; khi lửa đã cháy vào đường ống hút khói, khó tiếp cận thì dừng chữa cháy, đưa người ra ngoài và báo lực lượng chuyên nghiệp.');
    } else if (sp.src === 'sac') {
      cc.push('+ Ngắt nguồn điện sạc tại ổ cắm hoặc cầu dao khi tiếp cận được an toàn.');
      cc.push('+ Dùng ' + pt + ' phun vào gốc lửa khi đám cháy còn nhỏ; pin xe điện có thể bùng cháy trở lại, không đứng sát xe đang cháy.');
      cc.push('+ Khi nhiều xe đã bén lửa, khói dày lan lên cầu thang thì dừng chữa cháy, tập trung hướng dẫn người ở tầng trên lánh nạn và chờ lực lượng chuyên nghiệp.');
    } else {
      cc.push('+ Sau khi đã cắt điện khu vực cháy, dùng ' + pt + ' đứng ở đầu hướng gió, phía có lối rút lui, phun vào gốc lửa.');
      if (c.coNuoc) cc.push('+ Chỉ dùng nước (' + c.nuoc + ') để dập cháy hàng hoá, vật dụng thông thường sau khi đã cắt điện; không phun nước vào thiết bị điện đang có điện.');
      if (c.binhCO2 && (a.f.dientu || a.loai === 'phonghat')) cc.push('+ Ưu tiên bình khí CO2 đối với thiết bị điện, điện tử; không cầm vào loa phun khi phun.');
      cc.push('+ Dừng chữa cháy, đóng cửa khu vực cháy (nếu an toàn) và rút ra ngoài khi đám cháy lan rộng, khói dày, nhiệt lớn hoặc đã dùng hết bình mà không dập tắt được.');
    }
    if (a.f.giay || a.f.vai || a.f.go || a.f.nhua) cc.push('+ Sau khi dập tắt, kiểm tra, bới tách hàng hoá đã cháy, làm mát để chống cháy âm ỉ trở lại.');
    r.ChuaChay = cc.join('\n');
    return r;
  }

  /* ---------- Tình huống tai nạn, sự cố ---------- */
  var TN = {
    hangDo: { ten: 'Tình huống tai nạn, sự cố do hàng hoá đổ, đè gây mắc kẹt', khu: ['kho', 'trungbay'],
      gd: function (a, c) {
        return ['Khoảng 10 giờ 00 phút (giả định), tại ' + areaLabel(a) + ', trong lúc 01 người đang sắp xếp hàng hoá lên giá kệ, do hàng xếp quá cao, không chằng buộc, giá kệ bị nghiêng nên khối hàng phía trên đổ xuống, đè lên người đang làm việc.',
          'Diễn biến: hàng hoá đổ đè lên phần chân và thân người bị nạn, người bị nạn mắc kẹt, không tự thoát ra được, có biểu hiện đau, chảy máu. Đặc điểm: khối hàng đè có khối lượng lớn, giá kệ phía trên còn hàng hoá chưa ổn định. Khả năng sự cố thứ cấp: hàng hoá trên giá tiếp tục đổ xuống người bị nạn và người cứu nạn; giá kệ đổ hoàn toàn' + (a.f.dientu ? '; dây điện bị dập, đứt gây chập điện' : '') + '.',
          'Tình hình người bị nạn: 01 người bị mắc kẹt, có thể bị gãy xương, chấn thương phần mềm, trường hợp bị đè phần ngực có thể khó thở. Phạm vi sự cố: khoảng 03 m² tại vị trí giá kệ bị đổ. Các mối nguy hiểm chính: hàng hoá đổ thứ cấp, nâng vật nặng sai cách làm tổn thương thêm cho người bị nạn.',
          'Nhận định: người có mặt tại cơ sở có thể tổ chức cứu người bị nạn nếu khối hàng có thể nâng, chuyển bằng sức người; trường hợp khối hàng quá nặng hoặc người bị nạn nghi chấn thương cột sống thì phải gọi 114, 115 và chờ lực lượng chuyên nghiệp.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, báo người đứng đầu cơ sở; gọi 114, 115 và báo Công an ' + c.xa + ' khi không tự xử lý được hoặc người bị nạn bị thương nặng.',
          '+ Đánh giá nhanh tình trạng người bị nạn và khối hàng đè; khoanh vùng, không cho người không có nhiệm vụ vào khu vực; chèn, chống hoặc dỡ bớt hàng hoá phía trên giá kệ để không tiếp tục đổ xuống' + (a.f.dientu ? '; ngắt điện khu vực nếu dây điện bị ảnh hưởng' : '') + '.',
          '+ Tiến hành cứu nạn: dỡ dần hàng hoá từ phía trên xuống, không kéo mạnh người bị nạn ra khi khối hàng còn đè; nhiều người cùng nâng đều tay khối hàng, kê chèn chắc chắn từng nấc rồi mới đưa người bị nạn ra.',
          '+ Sơ cứu: cầm máu, cố định tạm thời chỗ nghi gãy xương; người bị nạn nghi chấn thương cột sống thì không di chuyển, trừ khi có nguy hiểm trực tiếp đến tính mạng, giữ ấm và theo dõi nhịp thở đến khi lực lượng y tế đến.',
          '+ Khi lực lượng chuyên nghiệp đến, báo cáo tình hình, vị trí, tình trạng người bị nạn và hỗ trợ theo yêu cầu.',
          '+ Lưu ý: không đứng phía dưới hoặc phía trước giá kệ đang nghiêng; không dùng tay không nâng vật sắc cạnh; sau khi xử lý, sắp xếp lại hàng hoá ổn định, không xếp quá cao.'].join('\n');
      } },
    nga: { ten: 'Tình huống tai nạn do ngã từ trên cao', khu: ['kho', 'trungbay', 'o', 'lophoc', 'phongnghi'],
      gd: function (a, c) {
        return ['Khoảng 09 giờ 00 phút (giả định), tại ' + areaLabel(a) + ', 01 người dùng thang để ' + (a.loai === 'kho' || a.loai === 'trungbay' ? 'lấy hàng hoá trên giá cao' : 'sửa chữa, lau dọn ở trên cao') + ', do thang không được giữ chắc, chân thang trượt nên người bị ngã từ độ cao khoảng 2,5 m xuống sàn.',
          'Diễn biến: người bị nạn ngã đập lưng và đầu xuống sàn, nằm bất động, đau vùng cổ, lưng. Đặc điểm: tai nạn xảy ra đột ngột, người bị nạn có thể bị chấn thương sọ não, cột sống. Khả năng sự cố thứ cấp: hàng hoá, đồ vật trên cao rơi theo; người xung quanh di chuyển người bị nạn sai cách làm chấn thương nặng thêm.',
          'Tình hình người bị nạn: 01 người, nghi chấn thương cột sống và vùng đầu. Phạm vi: khu vực chân thang khoảng 02 m². Các mối nguy hiểm chính: tổn thương cột sống do di chuyển sai cách, đồ vật rơi từ trên cao.',
          'Nhận định: người có mặt tại cơ sở thực hiện được việc sơ cứu ban đầu, gọi cấp cứu; việc vận chuyển người bị nạn do lực lượng y tế thực hiện.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, báo người đứng đầu cơ sở, gọi 115 thông báo rõ địa chỉ ' + (c.diaChi || CB('địa chỉ')) + ' và tình trạng người bị nạn; báo 114 khi cần hỗ trợ.',
          '+ Đánh giá nhanh: người bị nạn còn tỉnh hay không, còn thở hay không; khoanh vùng, dỡ thang và đồ vật có thể rơi xuống.',
          '+ Cứu nạn: không di chuyển, không nâng đầu, không xoay người bị nạn khi nghi chấn thương cột sống, trừ khi có nguy hiểm trực tiếp đến tính mạng (cháy, sập đổ); giữ cố định đầu, cổ ở tư thế thẳng trục.',
          '+ Sơ cứu: cầm máu vết thương, giữ ấm, theo dõi nhịp thở; người bị nạn ngừng thở thì thực hiện hồi sinh tim phổi nếu có người biết cách.',
          '+ Hỗ trợ lực lượng y tế đưa cáng vào, chỉ đường và cung cấp thông tin về diễn biến tai nạn.',
          '+ Lưu ý: khi làm việc trên cao phải có người giữ thang, thang đặt trên nền phẳng, chắc chắn.'].join('\n');
      } },
    dienGiat: { ten: 'Tình huống tai nạn do điện giật', khu: ['trungbay', 'phonghat', 'phongnghi', 'o', 'khambenh', 'lophoc', 'vanphong', 'letan', 'kho', 'sanxuat'],
      gd: function (a, c) {
        return ['Khoảng 16 giờ 00 phút (giả định), tại ' + areaLabel(a) + ', 01 người chạm tay vào ' + (a.loai === 'phongnghi' ? 'vỏ bình nóng lạnh bị rò điện trong phòng tắm' : 'ổ cắm, dây dẫn bị hở cách điện khi cắm thiết bị') + ' nên bị điện giật.',
          'Diễn biến: người bị nạn bị dòng điện giữ chặt, không tự thoát ra được, sau đó ngã xuống, bất tỉnh. Đặc điểm: dòng điện sinh hoạt 220 V, nguồn điện vẫn còn khi người cứu tiếp cận. Khả năng sự cố thứ cấp: người cứu chạm trực tiếp vào người bị nạn khi chưa ngắt điện cũng bị điện giật; chập điện gây cháy.',
          'Tình hình người bị nạn: 01 người, có thể ngừng thở, ngừng tim, bỏng điện tại vị trí tiếp xúc. Phạm vi: vị trí thiết bị rò điện, khoảng 02 m². Các mối nguy hiểm chính: điện giật dây chuyền cho người cứu, cháy do chập điện.',
          'Nhận định: người có mặt có thể xử lý nếu ngắt được nguồn điện ngay và biết sơ cứu ban đầu; cần gọi 115 ngay.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, ngắt ngay nguồn điện tại cầu dao, aptomat' + (c.cauDao ? ' (cầu dao tổng: ' + c.cauDao + ')' : '') + ' hoặc rút phích cắm; gọi 115, báo người đứng đầu cơ sở.',
          '+ Đánh giá nhanh, khoanh vùng: không chạm vào người bị nạn khi chưa ngắt điện; trường hợp chưa ngắt được điện, đứng trên vật cách điện khô, dùng gậy gỗ, nhựa khô gạt dây điện ra khỏi người bị nạn.',
          '+ Cứu nạn: sau khi đã tách người bị nạn khỏi nguồn điện, đưa ra nơi thoáng, khô ráo.',
          '+ Sơ cứu: kiểm tra nhịp thở; người bị nạn ngừng thở, ngừng tim thì thực hiện hồi sinh tim phổi liên tục đến khi lực lượng y tế đến; băng vết bỏng điện bằng gạc sạch.',
          '+ Hỗ trợ lực lượng chuyên nghiệp, cung cấp thông tin về thời gian bị điện giật, nguồn điện.',
          '+ Lưu ý: sau sự cố, kiểm tra, sửa chữa thiết bị rò điện, không đóng điện lại khi chưa khắc phục.'].join('\n');
      } },
    bong: { ten: 'Tình huống tai nạn do bỏng dầu, nước sôi tại khu vực bếp', khu: ['bepkd', 'bep'],
      gd: function (a, c) {
        return ['Khoảng 11 giờ 30 phút (giả định), tại ' + areaLabel(a) + ', trong lúc chế biến món ăn, 01 người làm việc trượt chân trên sàn bếp dính dầu mỡ, va vào nồi nước sôi, chảo dầu nóng làm đổ lên người.',
          'Diễn biến: dầu nóng, nước sôi đổ vào vùng tay, chân người bị nạn, người bị nạn ngã xuống sàn. Đặc điểm: nhiệt độ cao, vùng bỏng rộng. Khả năng sự cố thứ cấp: dầu tràn trên sàn gặp lửa bếp gây cháy; người cứu trượt ngã.',
          'Tình hình người bị nạn: 01 người bị bỏng vùng tay, chân. Phạm vi: khu vực bếp khoảng 03 m². Các mối nguy hiểm chính: bỏng sâu, cháy dầu tràn, trơn trượt.',
          'Nhận định: người có mặt có thể sơ cứu ban đầu, cần đưa người bị nạn đến cơ sở y tế.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, tắt bếp, khóa van gas; báo người đứng đầu cơ sở, gọi 115 khi bỏng rộng hoặc bỏng sâu.',
          '+ Đánh giá, khoanh vùng: rắc cát, khăn khô lên vùng dầu tràn, không để người khác đi vào khu vực trơn trượt.',
          '+ Cứu nạn: đưa người bị nạn ra khỏi khu vực bếp đến nơi thoáng.',
          '+ Sơ cứu: ngâm, xả vùng bỏng dưới vòi nước mát sạch 15 đến 20 phút, không bôi kem đánh răng, mỡ lên vết bỏng; không bóc vải dính vào vết bỏng; che vết bỏng bằng gạc sạch.',
          '+ Hỗ trợ lực lượng y tế, chuyển người bị nạn đến cơ sở y tế.',
          '+ Lưu ý: giữ sàn bếp khô ráo, không để dầu mỡ đọng trên sàn.'].join('\n');
      } },
    binhGasDo: { ten: 'Tình huống tai nạn, sự cố do bình gas đổ, đè khi bốc xếp', khu: ['gas', 'kho'],
      gd: function (a, c) {
        return ['Khoảng 08 giờ 30 phút (giả định), tại ' + areaLabel(a) + ', trong lúc bốc xếp bình gas từ xe xuống, 01 người làm việc bị trượt tay làm bình gas loại 45 kg đổ, đè lên chân.',
          'Diễn biến: bình gas đổ đè lên bàn chân người bị nạn, van bình bị va đập. Đặc điểm: bình nặng, van có thể bị hở gây rò rỉ khí gas. Khả năng sự cố thứ cấp: khí gas rò rỉ gặp nguồn lửa gây cháy, nổ; các bình xếp cạnh tiếp tục đổ.',
          'Tình hình người bị nạn: 01 người bị kẹt chân, có thể gãy xương bàn chân. Phạm vi: khoảng 02 m² tại vị trí bốc xếp. Các mối nguy hiểm chính: rò rỉ khí gas, bình đổ dây chuyền.',
          'Nhận định: người có mặt có thể xử lý nếu kiểm soát được van bình và các bình xung quanh; cần gọi 115 khi người bị nạn bị thương nặng.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, báo người đứng đầu cơ sở; gọi 115 khi người bị nạn bị thương nặng, gọi 114 khi có rò rỉ gas không khóa được.',
          '+ Đánh giá, khoanh vùng: kiểm tra van bình bị đổ, khóa van nếu an toàn; nếu có mùi gas thì không bật, tắt thiết bị điện, không dùng lửa, mở cửa thông thoáng; chèn giữ các bình xung quanh.',
          '+ Cứu nạn: 02 người cùng nâng bình gas theo phương thẳng đứng, nhấc ra khỏi chân người bị nạn, không lăn bình qua người bị nạn.',
          '+ Sơ cứu: cố định tạm thời vùng nghi gãy xương, cầm máu, theo dõi tình trạng người bị nạn.',
          '+ Hỗ trợ lực lượng chuyên nghiệp, cung cấp thông tin về bình gas, tình trạng rò rỉ.',
          '+ Lưu ý: bốc xếp bình gas phải có dụng cụ hỗ trợ, không quăng, ném, lăn bình.'].join('\n');
      } },
    ngatGas: { ten: 'Tình huống sự cố rò rỉ khí gas gây ngạt', khu: ['gas', 'bepkd', 'bep'],
      gd: function (a, c) {
        return ['Khoảng 07 giờ 00 phút (giả định), khi mở cửa ' + areaLabel(a) + ', người làm việc phát hiện mùi gas nồng nặc; nguyên nhân giả định do van của 01 bình gas bị hở, khí gas rò rỉ trong đêm khi cửa đóng kín.',
          'Diễn biến: khí gas tích tụ sát sàn trong không gian kín; 01 người vào trước bị choáng, ngã xuống sàn. Đặc điểm: nồng độ khí gas cao, có thể đạt giới hạn nổ. Khả năng sự cố thứ cấp: cháy, nổ khi có tia lửa điện (bật công tắc, cầu dao, điện thoại), người cứu bị ngạt.',
          'Tình hình người bị nạn: 01 người bị ngạt, choáng. Phạm vi: toàn bộ ' + nm(a.ten) + (a.dt ? ' (khoảng ' + fmt(a.dt) + ' m²)' : '') + '. Các mối nguy hiểm chính: nổ khí gas, ngạt khí.',
          'Nhận định: tình huống nguy hiểm, chỉ tiếp cận khi đã thông thoáng; cần gọi 114, 115 ngay.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện không bật, tắt bất kỳ thiết bị điện nào, không dùng lửa; hô hoán mọi người ra ngoài, ra khỏi khu vực rồi mới dùng điện thoại gọi 114, 115 và báo người đứng đầu cơ sở.',
          '+ Đánh giá, khoanh vùng: mở hết cửa để thông thoáng tự nhiên, không bật quạt điện; cấm lửa, cấm bật điện trong khu vực và xung quanh; nếu tiếp cận an toàn thì khóa van bình bị rò rỉ.',
          '+ Cứu nạn: chỉ vào khi khu vực đã thông thoáng, nín thở hoặc che mũi miệng, nhanh chóng đưa người bị nạn ra nơi thoáng khí.',
          '+ Sơ cứu: nới lỏng quần áo, theo dõi nhịp thở; ngừng thở thì thực hiện hồi sinh tim phổi đến khi lực lượng y tế đến.',
          '+ Hỗ trợ lực lượng chuyên nghiệp, chỉ vị trí bình rò rỉ, cầu dao điện.',
          '+ Lưu ý: không đóng, cắt cầu dao điện trong khu vực có gas vì có thể phát sinh tia lửa; chỉ cắt điện từ vị trí bên ngoài khu vực.'].join('\n');
      } },
    tranXang: { ten: 'Tình huống sự cố tràn đổ xăng dầu khi nhập hàng', khu: ['bomxang'],
      gd: function (a, c) {
        return ['Khoảng 06 giờ 30 phút (giả định), tại ' + areaLabel(a) + ', trong lúc xe bồn nhập xăng vào bể chứa, ống mềm bị tuột khỏi họng nhập làm khoảng 50 lít xăng tràn ra mặt sân.',
          'Diễn biến: xăng chảy loang trên mặt sân về phía rãnh thoát nước, hơi xăng bốc lên, 01 nhân viên bị xăng bắn vào mắt. Đặc điểm: hơi xăng nặng hơn không khí, tích tụ sát mặt đất. Khả năng sự cố thứ cấp: cháy, nổ khi gặp nguồn lửa, tia lửa từ xe ra vào; ô nhiễm môi trường.',
          'Tình hình người bị nạn: 01 người bị xăng bắn vào mắt. Phạm vi: khoảng 10 m² mặt sân. Các mối nguy hiểm chính: cháy, nổ hơi xăng, tổn thương mắt.',
          'Nhận định: lực lượng tại chỗ có thể xử lý nếu kịp thời dừng nhập hàng, ngăn nguồn lửa và thấm hút xăng tràn; trường hợp tràn lớn thực hiện theo hướng dẫn của cơ quan chuyên môn.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, dừng ngay việc nhập hàng, đóng van xe bồn; báo người đứng đầu cơ sở, gọi 114 khi tràn lớn.',
          '+ Đánh giá, khoanh vùng: dừng bán hàng, không cho phương tiện ra vào, cấm lửa, tắt các thiết bị điện không phòng nổ trong khu vực; dùng cát, vật liệu thấm hút ngăn xăng chảy vào rãnh thoát nước.',
          '+ Cứu nạn: đưa người bị nạn ra khỏi khu vực có hơi xăng.',
          '+ Sơ cứu: rửa mắt bằng nước sạch liên tục ít nhất 15 phút, không dụi mắt; đưa đến cơ sở y tế.',
          '+ Hỗ trợ lực lượng chuyên nghiệp, cung cấp thông tin về lượng xăng tràn.',
          '+ Lưu ý: thu gom cát, vật liệu thấm xăng để nơi an toàn, xử lý theo quy định.'].join('\n');
      } },
    giaoThong: { ten: 'Tình huống tai nạn do phương tiện va chạm trong khu vực cửa hàng', khu: ['bomxang'],
      gd: function (a, c) {
        return ['Khoảng 17 giờ 30 phút (giả định), tại ' + areaLabel(a) + ', 01 xe ô tô vào đổ xăng mất kiểm soát, va chạm với xe máy đang dừng chờ, làm 01 người ngã và bị kẹt dưới xe máy.',
          'Diễn biến: xe máy đổ, xăng trong bình nhiên liệu rò rỉ; người bị nạn bị thương ở chân. Đặc điểm: khu vực có hơi xăng, nhiều phương tiện. Khả năng sự cố thứ cấp: cháy do xăng rò rỉ gặp nhiệt động cơ, va chạm cột bơm.',
          'Tình hình người bị nạn: 01 người bị kẹt chân, chảy máu. Phạm vi: khoảng 06 m² quanh cột bơm. Các mối nguy hiểm chính: cháy xăng, phương tiện khác tiếp tục đi vào.',
          'Nhận định: lực lượng tại chỗ có thể xử lý nếu kịp thời dừng bơm, ngắt điện cột bơm và kiểm soát phương tiện.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, dừng bơm, ngắt điện cột bơm; gọi 115, báo người đứng đầu cơ sở, Công an ' + c.xa + '.',
          '+ Đánh giá, khoanh vùng: yêu cầu tắt máy các phương tiện, không cho xe ra vào; chuẩn bị sẵn bình chữa cháy tại chỗ.',
          '+ Cứu nạn: nhiều người cùng nâng xe máy theo phương thẳng đứng, đưa người bị nạn ra.',
          '+ Sơ cứu: cầm máu, cố định vùng nghi gãy xương; nghi chấn thương cột sống thì không di chuyển người bị nạn.',
          '+ Hỗ trợ lực lượng chuyên nghiệp, bảo vệ hiện trường.',
          '+ Lưu ý: thu dọn xăng rò rỉ bằng cát trước khi bán hàng trở lại.'].join('\n');
      } },
    tnMay: { ten: 'Tình huống tai nạn do máy móc cuốn, kẹp', khu: ['sanxuat'],
      gd: function (a, c) {
        return ['Khoảng 10 giờ 30 phút (giả định), tại ' + areaLabel(a) + ', 01 công nhân đứng máy bị ống tay áo cuốn vào bộ phận chuyển động, tay bị kẹp vào máy.',
          'Diễn biến: máy vẫn đang chạy, tay người bị nạn bị kẹp, chảy máu nhiều. Đặc điểm: máy có lưỡi cắt, bộ phận quay. Khả năng sự cố thứ cấp: người cứu bị cuốn vào máy khi máy chưa dừng; máy khởi động lại khi đang gỡ người bị nạn.',
          'Tình hình người bị nạn: 01 người bị thương nặng ở tay, có nguy cơ sốc do mất máu. Phạm vi: vị trí máy, khoảng 03 m². Các mối nguy hiểm chính: máy chưa được ngắt điện, mất máu.',
          'Nhận định: người có mặt xử lý được nếu ngắt điện, khóa máy ngay; cần gọi 115 và có thể cần lực lượng cứu nạn để tháo máy.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, bấm nút dừng khẩn cấp, ngắt điện máy tại aptomat; gọi 115, 114 khi không tự gỡ được người bị nạn; báo người đứng đầu cơ sở.',
          '+ Đánh giá, khoanh vùng: khóa máy, treo biển cấm đóng điện, cử người trông giữ cầu dao không để đóng điện lại.',
          '+ Cứu nạn: quay ngược bộ phận chuyển động bằng tay hoặc tháo vỏ máy để gỡ tay người bị nạn; không giật mạnh tay người bị nạn ra.',
          '+ Sơ cứu: cầm máu bằng băng ép, nâng cao chi bị thương; phần chi bị đứt (nếu có) bọc gạc sạch, cho vào túi kín đặt trong nước đá, chuyển cùng người bị nạn.',
          '+ Hỗ trợ lực lượng chuyên nghiệp tháo dỡ máy.',
          '+ Lưu ý: chỉ tiếp cận máy sau khi đã ngắt điện, khóa máy.'].join('\n');
      } },
    sapDo: { ten: 'Tình huống sự cố sập đổ trần, mái', khu: ['lophoc', 'vanphong', 'khac', 'trungbay'],
      gd: function (a, c) {
        return ['Khoảng 15 giờ 00 phút (giả định), sau trận mưa lớn kéo dài, tại ' + areaLabel(a) + ' một phần ' + (c.S.ct.tranGia ? 'trần giả' : 'mái') + ' bị sụt, rơi xuống, đè lên 01 người đang ở bên dưới.',
          'Diễn biến: vật liệu trần, mái rơi xuống, người bị nạn bị đè phần lưng, chân. Đặc điểm: phần kết cấu còn lại có thể tiếp tục sập; dây điện, đèn bị kéo đứt. Khả năng sự cố thứ cấp: sập đổ tiếp, điện giật do dây điện đứt.',
          'Tình hình người bị nạn: 01 người bị mắc kẹt, có thể bị chấn thương đầu, cột sống. Phạm vi: khoảng 06 m². Các mối nguy hiểm chính: sập đổ thứ cấp, điện giật.',
          'Nhận định: người có mặt chỉ tiếp cận khi kết cấu phía trên đã ổn định và đã ngắt điện; cần gọi 114, 115.'].join('\n');
      },
      xl: function (a, c) {
        return ['+ Người phát hiện hô hoán, đưa người khác ra khỏi khu vực; gọi 114, 115, báo người đứng đầu cơ sở.',
          '+ Đánh giá, khoanh vùng: ngắt điện khu vực; quan sát phần kết cấu còn lại, không đứng dưới phần trần, mái có nguy cơ sập tiếp.',
          '+ Cứu nạn: dỡ nhẹ vật liệu đè từ ngoài vào, kê chèn chắc chắn; nghi chấn thương cột sống thì không di chuyển người bị nạn, trừ khi có nguy hiểm trực tiếp đến tính mạng.',
          '+ Sơ cứu: cầm máu, giữ ấm, theo dõi nhịp thở.',
          '+ Hỗ trợ lực lượng chuyên nghiệp.',
          '+ Lưu ý: không cho sử dụng lại khu vực khi chưa được kiểm tra, khắc phục.'].join('\n');
      } }
  };

  function tnOptions(c) {
    var opts = c.P.tn.slice();
    if (c.S.ct.tranGia && opts.indexOf('sapDo') < 0) opts.push('sapDo');
    if (c.gasSo && opts.indexOf('ngatGas') < 0) opts.push('ngatGas');
    if ((c.has('bep') || c.has('bepkd')) && opts.indexOf('bong') < 0) opts.push('bong');
    if (c.has('sanxuat') && opts.indexOf('tnMay') < 0) opts.push('tnMay');
    if ((c.has('kho') || c.has('trungbay')) && opts.indexOf('hangDo') < 0) opts.push('hangDo');
    if (opts.indexOf('dienGiat') < 0) opts.push('dienGiat');
    return opts.filter(function (k) { return TN[k]; });
  }

  function buildTN(key, c) {
    var t = TN[key] || TN.dienGiat;
    var a = pickArea(c, t.khu);
    return { TN_Loai: '2.1. ' + t.ten, TN_GiaDinh: t.gd(a, c), TN_XuLy: t.xl(a, c) };
  }

  /* ---------- Nội quy ---------- */
  function noiQuyPCCC(c) {
    var S = c.S, P = c.P, d = [], k = 0;
    var D = function (title, items) { k++; d.push('Điều ' + k + '. ' + title); items.filter(Boolean).forEach(function (it, i) { d.push((i + 1) + '. ' + it); }); };
    var doiTuong = P === PROFILE.truong ? 'cán bộ, giáo viên, nhân viên, học sinh và người đến làm việc' : (P === PROFILE.truso ? 'cán bộ, nhân viên và người đến liên hệ công tác' : 'chủ cơ sở, người làm việc, thành viên gia đình và ' + P.khach);
    D('Quy định chung', [
      'Nội quy này quy định việc bảo đảm an toàn phòng cháy, chữa cháy và cứu nạn, cứu hộ tại ' + c.ten + '; áp dụng đối với ' + doiTuong + '.',
      'Phòng cháy, chữa cháy và cứu nạn, cứu hộ là trách nhiệm của mọi người; mọi người có trách nhiệm chấp hành nội quy này và hướng dẫn của người được phân công thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ.'
    ]);
    var lua = ['Không sử dụng lửa, đun nấu ngoài khu vực bếp; không để bếp đang đun khi không có người trông coi.'];
    if (trim(S.sinhHoat.thoCung) || c.has('tho')) lua.push('Thắp hương, đèn, nến tại nơi thờ cúng phải có người trông coi; không để hương, nến gần rèm, giấy và vật liệu dễ cháy; đốt vàng mã ở nơi an toàn, xa hàng hoá, có dụng cụ chứa tàn tro.');
    lua.push('Không hút thuốc lá tại ' + list(c.areas.filter(function (a) { return ['kho', 'trungbay', 'gas', 'bomxang', 'phonghat', 'sanxuat'].indexOf(a.loai) >= 0; }).map(function (a) { return nm(a.ten); })) + '; không vứt tàn thuốc, que diêm còn cháy vào thùng rác.');
    if (c.has('sanxuat')) lua.push('Việc cắt, hàn, mài phát sinh tia lửa chỉ thực hiện khi đã dọn sạch chất cháy xung quanh và có người trông coi, có phương tiện chữa cháy tại chỗ.');
    D('Quản lý nguồn lửa, nguồn nhiệt', lua.map(function (x) { return x.replace(/^Không hút thuốc lá tại ;/, 'Không hút thuốc lá tại khu vực có hàng hoá dễ cháy;'); }));
    var chat = [];
    if (c.has('trungbay') || c.has('kho')) chat.push('Hàng hoá sắp xếp gọn gàng theo từng loại, không xếp quá cao gây đổ; để cách bóng đèn, thiết bị phát nhiệt và dây dẫn điện tối thiểu 0,5 m.');
    if (c.allF.batlua || c.allF.con) chat.push('Bật lửa, cồn và hàng hoá dễ cháy khác để riêng, xa nguồn nhiệt và thiết bị điện.');
    if (c.gasSo || c.has('gas')) chat.push('Bình gas để ở tư thế đứng, nơi thông thoáng, không để chung với nguồn nhiệt, thiết bị phát tia lửa; không xếp chồng, không lăn, quăng ném bình; thường xuyên kiểm tra rò rỉ tại van, dây dẫn bằng nước xà phòng, không dùng lửa để thử.');
    if (c.has('gas')) chat.push('Chỉ nhập, bán bình gas còn nguyên niêm phong, có nguồn gốc rõ ràng; không san chiết gas trái phép.');
    if (c.allF.xang || c.has('bomxang')) chat.push('Không bán xăng dầu cho khách khi xe chưa tắt máy; không bán xăng dầu vào can nhựa không đúng quy định; khi nhập hàng phải dừng bán hàng tại khu vực họng nhập.');
    if (c.allF.son) chat.push('Sơn, dung môi đậy kín, để nơi riêng, thoáng gió, xa nguồn nhiệt; giẻ lau dính sơn, dầu mỡ thu gom vào thùng kín có nắp.');
    if (c.has('phonghat')) chat.push('Không tự ý thay đổi, bổ sung vật liệu tiêu âm, trang trí dễ cháy trong phòng hát; không để vật liệu dễ cháy che khuất đèn, thiết bị điện.');
    if (c.has('phongnghi')) chat.push('Khách lưu trú không mang chất dễ cháy, nổ vào phòng nghỉ; không hút thuốc trên giường, không đun nấu trong phòng nghỉ.');
    if (c.has('bepkd') || c.has('bep')) chat.push('Thường xuyên vệ sinh dầu mỡ bám tại khu vực bếp, chụp và đường ống hút khói.');
    if (c.xeDien) chat.push('Sạc xe điện tại vị trí riêng, xa lối thoát nạn và hàng hoá dễ cháy, có người trông coi; không sạc qua đêm.');
    if (c.has('sanxuat')) chat.push('Thu dọn mùn cưa, bụi, phế liệu dễ cháy hằng ngày sau ca làm việc.');
    if (!chat.length) chat.push('Chất, hàng hoá dễ cháy để gọn gàng, xa nguồn nhiệt, thiết bị điện.');
    D('Quản lý chất, hàng hoá dễ cháy, nổ', chat);
    var loi = ['Lối đi, lối thoát nạn' + (c.loiChinh ? ' (' + c.loiChinh + ')' : '') + ' phải thông thoáng; không để hàng hoá, xe, vật dụng cản trở lối đi, cầu thang, cửa ra vào.'];
    if (S.thoatNan.cuaCuon) loi.push('Cửa cuốn phải mở được bằng tay khi mất điện; không khóa cửa ra vào khi bên trong có người mà không để chìa khóa ở vị trí dễ lấy.');
    else loi.push('Không khóa cửa ra vào khi bên trong có người mà không để chìa khóa ở vị trí dễ lấy, mọi người đều biết.');
    if (c.loiPhu) loi.push('Giữ lối thoát nạn khẩn cấp (' + c.loiPhu + ') luôn sử dụng được.');
    if (P === PROFILE.nhanghi || c.has('phonghat')) loi.push('Hướng dẫn khách về lối thoát nạn khi nhận phòng; không khóa cửa phòng từ bên ngoài khi có khách bên trong.');
    D('Lối thoát nạn và sắp xếp mặt bằng', loi);
    D('Quản lý phương tiện phòng cháy, chữa cháy', [
      'Phương tiện phòng cháy, chữa cháy hiện có gồm ' + (c.binhText || 'bình chữa cháy xách tay') + '; phương tiện phải đặt ở nơi dễ thấy, dễ lấy; không di chuyển, sử dụng vào việc khác.',
      'Người được phân công kiểm tra phương tiện định kỳ, ghi vào sổ theo dõi; phát hiện hư hỏng, hết hạn phải báo chủ cơ sở để thay thế, bảo dưỡng kịp thời.',
      'Mọi người làm việc tại cơ sở phải biết cách sử dụng phương tiện chữa cháy tại chỗ.'
    ]);
    var xl = ['Người phát hiện cháy hô hoán, báo động cho mọi người biết.', 'Gọi điện thoại báo cháy theo số 114.', 'Hướng dẫn mọi người thoát nạn ra nơi an toàn, ưu tiên ' + (c.dacBiet || 'người già, trẻ em') + '.',
      'Ngắt điện khu vực cháy' + (c.cauDao ? ' tại cầu dao tổng (' + c.cauDao + ')' : '') + ' khi thực hiện được an toàn.',
      'Dùng phương tiện chữa cháy tại chỗ để dập cháy ban đầu nếu bảo đảm an toàn; không dùng nước để dập cháy thiết bị điện khi chưa cắt điện' + (c.allF.xang || c.allF.dauan || c.allF.son ? ', xăng dầu, dầu ăn, sơn, dung môi' : '') + '.',
      'Không cố chữa cháy khi đám cháy đã lan rộng, nhiều khói, nhiệt; khi đó phải thoát ra ngoài, đóng cửa khu vực cháy nếu an toàn và chờ lực lượng Cảnh sát phòng cháy, chữa cháy và cứu nạn, cứu hộ.'];
    if (c.gasSo || c.has('gas') || c.has('bepkd')) xl.push('Khi phát hiện rò rỉ khí gas: khóa van bình nếu an toàn, mở cửa thông thoáng, không bật, tắt thiết bị điện, không dùng lửa; ra ngoài rồi mới dùng điện thoại gọi báo.');
    xl.push('Khi xảy ra tai nạn, sự cố: báo người đứng đầu cơ sở, gọi 114, 115; ngắt nguồn điện trước khi tiếp cận người bị điện giật.');
    D('Xử lý khi xảy ra cháy, tai nạn, sự cố', xl);
    D('Trách nhiệm thực hiện', [
      'Chủ cơ sở chịu trách nhiệm tổ chức thực hiện nội quy này, phổ biến cho mọi người làm việc, sinh sống tại cơ sở.',
      'Người vi phạm nội quy, tùy theo mức độ, bị nhắc nhở hoặc xử lý theo quy định của pháp luật.'
    ]);
    return d.join('\n');
  }

  function noiQuyDien(c) {
    var S = c.S, d = [], k = 0;
    var D = function (title, items) { k++; d.push('Điều ' + k + '. ' + title); items.filter(Boolean).forEach(function (it, i) { d.push((i + 1) + '. ' + it); }); };
    D('Quy định chung', ['Nội quy này quy định việc sử dụng điện an toàn tại ' + c.ten + '; mọi người làm việc, sinh sống tại cơ sở có trách nhiệm thực hiện.']);
    D('Sử dụng điện đúng công suất', ['Sử dụng thiết bị điện phù hợp với công suất của dây dẫn, ổ cắm, aptomat; không cắm nhiều thiết bị công suất lớn vào cùng một ổ cắm.',
      'Không tự ý đấu nối, câu móc, kéo thêm dây dẫn điện; việc sửa chữa, lắp đặt điện do người có chuyên môn thực hiện.',
      'Không thay dây chảy cầu chì, aptomat bằng dây đồng, dây nhôm hoặc thiết bị có dòng định mức lớn hơn quy định.']);
    D('Bố trí dây dẫn, thiết bị điện', ['Dây dẫn điện đi trong ống, máng bảo vệ hoặc cố định chắc chắn; không để dây dẫn đi qua, đè dưới hàng hoá, vật liệu dễ cháy.',
      'Thiết bị điện phát nhiệt (bóng đèn, bàn là, ấm đun, bếp điện) để cách xa vật liệu dễ cháy' + (c.has('trungbay') || c.has('kho') ? '; bóng đèn trong khu vực hàng hoá cách hàng hoá tối thiểu 0,5 m' : '') + '.',
      'Cầu dao tổng' + (c.cauDao ? ' (' + c.cauDao + ')' : '') + ' bố trí ở vị trí dễ thao tác, không để hàng hoá che chắn.']);
    D('Kiểm tra hệ thống điện', ['Thường xuyên kiểm tra dây dẫn, ổ cắm, phích cắm; phát hiện dây dẫn bị hở, nóng, ổ cắm cháy xém, có mùi khét phải ngừng sử dụng và sửa chữa ngay.',
      S.dien.thietBi ? 'Định kỳ vệ sinh, bảo dưỡng thiết bị điện hoạt động thường xuyên (' + trim(S.dien.thietBi) + ').' : 'Định kỳ vệ sinh, bảo dưỡng thiết bị điện hoạt động thường xuyên.']);
    var ngat = ['Tắt các thiết bị điện không cần thiết khi ra khỏi phòng, khi hết giờ làm việc; rút phích cắm thiết bị sạc khi đã sạc đầy.'];
    if (c.xeDien) ngat.push('Sạc xe điện bằng bộ sạc đúng chủng loại, có người trông coi; không sạc xe điện qua đêm, không sạc tại lối đi, cầu thang.');
    if (c.has('phonghat')) ngat.push('Tắt thiết bị âm thanh, đèn trang trí, điều hoà tại phòng hát ngay sau khi khách ra về.');
    if (c.has('phongnghi')) ngat.push('Kiểm tra, tắt điều hoà, bình nóng lạnh và thiết bị điện trong phòng nghỉ sau khi khách trả phòng.');
    D('Ngắt điện khi không sử dụng', ngat);
    D('Xử lý sự cố điện', ['Khi có sự cố chập điện, cháy thiết bị điện: ngắt ngay nguồn điện, dùng bình bột hoặc bình khí CO2 để dập cháy; không dùng nước khi chưa cắt điện.',
      'Khi có người bị điện giật: ngắt nguồn điện trước khi tiếp cận người bị nạn, sơ cứu và gọi 115.']);
    D('Trách nhiệm thực hiện', ['Chủ cơ sở chịu trách nhiệm tổ chức thực hiện nội quy này.', 'Mọi người có trách nhiệm chấp hành; người vi phạm, tùy theo mức độ, bị nhắc nhở hoặc xử lý theo quy định.']);
    return d.join('\n');
  }

  /* ---------- Kiến nghị của Công an xã ---------- */
  function kienNghi(c) {
    var S = c.S, k = [];
    var add = function (cd, nd) { k.push({ chuDe: cd, noiDung: nd }); };
    if (!c.binhSo) add('Trang bị bình chữa cháy', 'Cơ sở chưa có bình chữa cháy xách tay. Đề nghị trang bị bình chữa cháy xách tay (bình bột hoặc bình khí CO2) phù hợp với chất cháy tại cơ sở, đặt ở nơi dễ thấy, dễ lấy, gần lối ra vào và khu vực có nguy cơ cháy.');
    if (!c.noiQuy) add('Nội quy, tiêu lệnh', 'Cơ sở chưa có nội quy, tiêu lệnh phòng cháy, chữa cháy. Đề nghị niêm yết nội quy, tiêu lệnh tại vị trí dễ thấy, gần lối ra vào.');
    if (c.nguLai && c.soTang > 1 && (c.soLoi == null || c.soLoi <= 1) && !c.loiPhu)
      add('Lối thoát nạn thứ hai', 'Cơ sở có người ngủ lại ở tầng trên nhưng chỉ có 01 lối thoát nạn đi qua khu vực kinh doanh tầng 1. Đề nghị tạo lối thoát nạn khẩn cấp từ các tầng trên (ô cửa mở được ra ban công, mái nhà liền kề hoặc lắp đặt thang dây, thang thoát hiểm) và hướng dẫn mọi người trong gia đình cách sử dụng.');
    else if (!c.nguLai && c.soTang > 1 && (c.soLoi == null || c.soLoi <= 1) && !c.loiPhu && (c.khach >= 20 || ['karaoke', 'anuong', 'nhanghi', 'truong', 'yte'].indexOf(S.coSo.loaiHinh) >= 0))
      add('Lối thoát nạn', 'Cơ sở có ' + n2(c.soTang) + ' tầng, lúc đông có khoảng ' + (c.khach ? n2(c.khach) : 'nhiều') + ' người nhưng chỉ có 01 lối thoát nạn' + (c.loiChinh ? ' (' + c.loiChinh + ')' : '') + '. Đề nghị rà soát, bố trí thêm lối thoát nạn hoặc lối ra khẩn cấp từ các tầng trên theo quy chuẩn hiện hành; giữ hành lang, cầu thang luôn thông thoáng, không để vật dụng cản trở; duy trì đèn chiếu sáng sự cố, biển chỉ dẫn thoát nạn hoạt động tốt.');
    if (S.thoatNan.songSat) add('Song sắt, khung bảo vệ', 'Cửa sổ, ban công có song sắt, khung bảo vệ cố định. Đề nghị làm ô cửa mở được từ bên trong (có khóa, chìa để ở vị trí dễ lấy) để thoát nạn và cứu nạn khi có cháy.');
    if (S.thoatNan.cuaCuon) add('Cửa cuốn', 'Đề nghị kiểm tra bảo đảm cửa cuốn mở được bằng tay khi mất điện; trang bị bộ lưu điện cho cửa cuốn hoặc bố trí cửa phụ mở được từ bên trong.');
    if (c.xeDien && trim(S.sinhHoat.sacViTri)) add('Sạc xe điện', 'Cơ sở sạc xe điện tại ' + trim(S.sinhHoat.sacViTri) + '. Đề nghị bố trí vị trí sạc riêng, xa lối thoát nạn, cầu thang và hàng hoá dễ cháy; không sạc qua đêm, không để xe sạc khi không có người trông coi.');
    if (c.gasSo || c.has('gas')) add('Bảo quản bình gas', 'Đề nghị bố trí khu vực để bình gas thông thoáng, tách biệt với khu vực để ở và nguồn nhiệt; bình để đứng, không xếp chồng; thường xuyên kiểm tra rò rỉ tại van, dây dẫn' + (c.has('gas') ? '; chỉ kinh doanh bình gas có niêm phong, nguồn gốc rõ ràng và chấp hành các điều kiện kinh doanh khí theo quy định' : '') + '.');
    if (c.has('phonghat')) {
      add('Vật liệu trong phòng hát', 'Đề nghị không sử dụng vật liệu dễ cháy (mút, xốp, nỉ) để tiêu âm, trang trí trong phòng hát; thay thế bằng vật liệu không cháy hoặc khó cháy.');
      if (!S.heThong.denSuCo || !S.heThong.chiDan) add('Đèn chiếu sáng sự cố, chỉ dẫn thoát nạn', 'Đề nghị lắp đặt đèn chiếu sáng sự cố và biển chỉ dẫn thoát nạn tại hành lang, cầu thang, lối ra vào và các phòng hát.');
      if (!S.heThong.baoChay) add('Báo cháy', 'Đề nghị lắp đặt thiết bị báo cháy để phát hiện sớm đám cháy và thông báo kịp thời cho khách trong các phòng hát.');
    }
    if (c.P === PROFILE.nhanghi && (!S.heThong.denSuCo || !S.heThong.chiDan)) add('Đèn chiếu sáng sự cố, chỉ dẫn thoát nạn', 'Đề nghị lắp đặt đèn chiếu sáng sự cố, biển chỉ dẫn thoát nạn tại hành lang, cầu thang và dán sơ đồ thoát nạn sau cửa các phòng nghỉ.');
    if (c.nguLai && !S.heThong.baoChay && c.P !== PROFILE.karaoke) add('Thiết bị báo cháy', 'Cơ sở có người ngủ lại ban đêm. Khuyến khích lắp đặt thiết bị báo cháy (đầu báo khói độc lập hoặc báo cháy kết nối) tại khu vực kinh doanh, kho, nơi để xe để phát hiện sớm đám cháy vào ban đêm.');
    if (c.has('kho') || c.has('trungbay')) add('Sắp xếp hàng hoá', 'Đề nghị sắp xếp hàng hoá gọn gàng, không xếp chắn lối đi, cầu thang, cửa ra vào; giữ khoảng cách giữa hàng hoá với bóng đèn, thiết bị điện.');
    if (c.allF.son) add('Sơn, dung môi', 'Đề nghị để sơn, dung môi trong khu vực riêng, thông gió, xa nguồn nhiệt và thiết bị phát tia lửa; chỉ để lượng đủ dùng trong ngày tại khu vực sản xuất.');
    if (c.has('sanxuat')) add('Vệ sinh công nghiệp', 'Đề nghị thu dọn mùn cưa, bụi, phế liệu dễ cháy sau mỗi ca làm việc; kiểm tra, bảo dưỡng máy móc, dây dẫn điện cấp cho máy.');
    if (trim(S.sinhHoat.thoCung) || c.has('tho')) add('Nơi thờ cúng', 'Đề nghị không để nơi thờ cúng sát vật liệu dễ cháy; thắp hương, đèn, nến phải có người trông coi; đốt vàng mã ở vị trí an toàn.');
    if (c.mai === 'ton' && c.nguLai && !S.ct.tranGia) add('Mái tôn', 'Khu vực dưới mái tôn có người ngủ, nhiệt và khói tích tụ nhanh khi cháy. Đề nghị không để chất cháy sát mái, bảo đảm có cửa, ô thoáng thoát khói.');
    add('Hệ thống điện', 'Đề nghị kiểm tra hệ thống điện, thay thế dây dẫn, ổ cắm hư hỏng; lắp aptomat bảo vệ cho từng nhánh và cho thiết bị công suất lớn; không câu móc, đấu nối tùy tiện.');
    add('Hồ sơ, phương án', 'Đề nghị lập, lưu giữ hồ sơ quản lý phòng cháy, chữa cháy của cơ sở; phổ biến phương án chữa cháy, cứu nạn, cứu hộ cho người làm việc, thành viên gia đình và tổ chức thực tập phương án ít nhất 01 lần trong năm.');
    add('Báo cáo định kỳ', 'Đề nghị định kỳ tự kiểm tra, ghi biên bản tự kiểm tra (Mẫu PC02) và báo cáo kết quả thực hiện công tác phòng cháy, chữa cháy, cứu nạn, cứu hộ (Mẫu PC04) trước ngày 15 tháng 6 và ngày 15 tháng 12 hằng năm.');
    if (c.coNuoc === false || !c.nuoc) add('Nguồn nước', 'Khuyến khích bố trí bể, thùng chứa nước, xô, chậu tại cơ sở để phục vụ chữa cháy ban đầu đối với chất cháy thông thường.');
    return k;
  }

  /* ---------- Rà soát thông tin còn thiếu ---------- */
  function missing(c) {
    var S = c.S, m = [];
    if (!trim(S.coSo.ten)) m.push('Tên cơ sở');
    if (!c.diaChi) m.push('Địa chỉ cơ sở');
    if (!c.soTang) m.push('Số tầng');
    if (!trim(S.ct.ketCau)) m.push('Kết cấu tường, sàn');
    if (c.areas.some(function (a) { return !a.dt; })) m.push('Diện tích từng khu vực');
    if (c.areas.some(function (a) { return !a.vd; })) m.push('Hàng hoá, vật dụng tại từng khu vực');
    if (c.soLoi == null) m.push('Số lối thoát nạn');
    if (!c.loiChinh) m.push('Mô tả lối thoát nạn chính');
    if (c.nguLai == null) m.push('Số người ngủ lại ban đêm (ghi 0 nếu không có)');
    if (c.lamViec == null) m.push('Số người làm việc');
    if (!c.cauDao) m.push('Vị trí cầu dao tổng');
    if (!c.pts.length) m.push('Phương tiện PCCC hiện có');
    if (!c.nuoc) m.push('Nguồn nước (ghi "không có" nếu không có)');
    if (!trim(S.giaoThong)) m.push('Đường giao thông cho xe chữa cháy');
    if (!c.n) m.push('Người được phân công');
    (S.phanCong || []).forEach(function (x, i) { if ((trim(x.hoTen) || trim(x.chucVu)) && !trim(x.canCuoc)) m.push('Số căn cước của người được phân công thứ ' + (i + 1)); });
    return m;
  }

  /* ---------- Phân tích tổng hợp ---------- */
  function analyze(S, tnKey) {
    var c = ctx(S), R = {};
    ['a', 'b', 'c', 'd', 'dd', 'e', 'g'].forEach(function (g) {
      var gc = groupContent(g, c);
      if (g === 'a' || g === 'b') {
        R[g + '_QuyMo'] = gc ? gc.quyMo : 'Không có.';
        R[g + '_DacDiem'] = gc ? gc.dacDiem : 'Không có.';
        R[g + '_NguonNhiet'] = gc ? gc.nguonNhiet : 'Không có.';
      } else {
        R[g + '_All'] = gc ? '- Quy mô: ' + gc.quyMo + '\n- Đặc điểm nguy hiểm cháy, nổ: ' + gc.dacDiem.replace(/\n/g, '\n') + '\n- Nguồn nhiệt có khả năng gây cháy:\n' + gc.nguonNhiet : 'Không có.';
      }
    });
    Object.assign(R, notes(c));
    var sc = chooseScenarios(c);
    sc.forEach(function (sp, i) {
      var n = i + 1, t = tasks(sp, c);
      R['TH' + n + '_Ten'] = '1.' + n + '. Tình huống ' + n + ': Cháy tại ' + nm(sp.a.ten) + (sp.dem ? ' vào ban đêm' : (sp.evening ? ' trong giờ hoạt động buổi tối' : ' trong giờ làm việc'));
      R['TH' + n + '_GiaDinh'] = giaDinh(sp, c, n);
      Object.keys(t).forEach(function (k) { R['TH' + n + '_' + k] = t[k]; });
    });
    var opts = tnOptions(c);
    var key = tnKey && opts.indexOf(tnKey) >= 0 ? tnKey : opts[0];
    Object.assign(R, buildTN(key, c));
    R.TN_Key = key;
    R.NoiQuyPCCC = noiQuyPCCC(c);
    R.NoiQuyDien = noiQuyDien(c);
    R.KienNghi = kienNghi(c);
    R.CanBoSung = missing(c);
    R.TN_Options = opts.map(function (k) { return { key: k, ten: TN[k].ten }; });
    return R;
  }

  return { analyze: analyze, PROFILE: PROFILE, KIND: KIND, GROUP: GROUP, TN: TN, ctx: ctx, n2: n2, fmt: fmt, num: num };
})();

;
/* ===== Soạn từng văn bản của bộ hồ sơ ===== */
var DOCS = (function () {
  'use strict';
  var D = DOCX, p = D.p, T = D.table;
  var TW = 9128, TWL = 14286; // bề rộng vùng chữ (twips): khổ dọc, khổ ngang
  var trim = function (s) { return String(s || '').trim(); };
  var up = function (s) { return trim(s).toLocaleUpperCase('vi'); };
  var dots = function (n) { return new Array((n || 30) + 1).join('.'); };
  var val = function (v, n) { return trim(v) || dots(n || 30); };
  var n2 = ENGINE.n2, fmt = ENGINE.fmt, num = ENGINE.num;

  function stripVN(s) { return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').replace(/đ/g, 'd').replace(/Đ/g, 'D'); }
  function kyHieu(S) {
    if (trim(S.coSo.kyHieu)) return up(S.coSo.kyHieu).replace(/\s+/g, '');
    var w = stripVN(S.coSo.ten).replace(/[^A-Za-z0-9 ]/g, ' ').split(/\s+/).filter(Boolean);
    var k = w.map(function (x) { return x[0]; }).join('').toUpperCase();
    return k ? k.slice(0, 6) : 'CS';
  }
  function dateParts(S) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(trim(S.hoSo && S.hoSo.ngay));
    if (!m) return null;
    var d = +m[3], mo = +m[2];
    return { d: d < 10 ? '0' + d : String(d), m: mo < 3 ? '0' + mo : String(mo), y: m[1], short: m[3] + '/' + m[2] + '/' + m[1] };
  }
  function dateLine(S, V) {
    var dp = dateParts(S), dd = trim(V.diaDanh) || 'Bình Mỹ';
    return dp ? dd + ', ngày ' + dp.d + ' tháng ' + dp.m + ' năm ' + dp.y : dd + ', ngày      tháng      năm 20...';
  }
  function ngayNgan(S) { var dp = dateParts(S); return dp ? dp.short : '...../...../20....'; }

  // Khối tiêu đề hai cột: trái (cơ quan/cơ sở), phải (Quốc hiệu, tiêu ngữ)
  // Đường kẻ ngắn dưới tiêu ngữ, tên cơ quan (đoạn rỗng có viền dưới)
  function rule(l, r) { return p([{ t: '', sz: 2 }], { borderBottom: true, left: l, right: r, after: 0, line: 0.25, sz: 2 }); }
  function header(leftLines, right, so, S, V, opts) {
    opts = opts || {};
    var LW = 3500, RW = TW - LW;
    var left = leftLines.map(function (l) {
      return p([{ t: l.t, b: l.b }], { align: 'center', sz: 13, after: 0, line: 1 });
    });
    left.push(rule(1.9, 1.9));
    left.push(p(so ? 'Số: ' + so : '', { align: 'center', sz: 13, before: 6, after: 0 }));
    if (opts.trichYeu) left.push(p(opts.trichYeu, { align: 'center', sz: 12, after: 0, line: 1 }));
    var r = [p([{ t: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', b: true }], { align: 'center', sz: 12.5, after: 0, line: 1 }),
      p([{ t: 'Độc lập - Tự do - Hạnh phúc', b: true }], { align: 'center', sz: 13.5, after: 0, line: 1 }), rule(1.75, 1.75)];
    if (right !== false) r.push(p([{ t: dateLine(S, V), i: true }], { align: 'center', sz: 14, before: 8, after: 0 }));
    return T([[{ c: left, valign: 'top' }, { c: r, valign: 'top' }]], { widths: [LW, RW], borders: false });
  }
  function coSoHeader(S, V, so, opts) {
    var lines = [];
    if (trim(V.capTrenCoSo)) lines.push({ t: up(V.capTrenCoSo), b: false });
    lines.push({ t: up(S.coSo.ten) || 'TÊN CƠ SỞ', b: true });
    return header(lines, !(opts && opts.noDate), so, S, V, opts);
  }
  function mauLabel(m) {
    return p([{ t: m, b: true }], { align: 'right', sz: 12, after: 0 });
  }
  function title(t, sub) {
    var x = p([{ t: t, b: true }], { align: 'center', sz: 14, before: 12, after: 0, keepNext: true });
    if (sub) x += p([{ t: sub, b: true }], { align: 'center', sz: 14, after: 0, keepNext: true });
    return x;
  }
  function shortLine() { return p('', { align: 'center', borderBottom: true, left: 6.2, right: 6.2, after: 6, line: 0.6 }); }
  function signRow(leftXml, chucDanh, hoTen, kyNote) {
    var right = [p([{ t: up(chucDanh), b: true }], { align: 'center', sz: 14, after: 0, keepNext: true })];
    if (kyNote) right.push(p([{ t: kyNote, i: true }], { align: 'center', sz: 13, after: 0 }));
    right.push(p('', { after: 0 }), p('', { after: 0 }), p('', { after: 0 }), p('', { after: 0 }));
    right.push(p([{ t: trim(hoTen), b: true }], { align: 'center', sz: 14, after: 0 }));
    return T([[{ c: leftXml || [p('')], valign: 'top' }, { c: right, valign: 'top' }]], { widths: [4300, TW - 4300], borders: false });
  }
  function noiNhan(items) {
    var x = [p([{ t: 'Nơi nhận:', b: true, i: true }], { sz: 12, after: 0, line: 1 })];
    items.forEach(function (it, i) { x.push(p('- ' + it + (i === items.length - 1 ? '.' : ';'), { sz: 11, after: 0, line: 1 })); });
    return x;
  }
  function H(t, o) { return p([{ t: t, b: true }], Object.assign({ align: 'both', first: 1, before: 3, after: 3, keepNext: true }, o || {})); }
  function L(t, o) { return p(t, Object.assign({ align: 'both', first: 1, after: 3 }, o || {})); }
  function LB(label, value, o) { return p([{ t: label }, { t: value }], Object.assign({ align: 'both', first: 1, after: 3 }, o || {})); }
  function multi(text) { return D.paras(text || '', { dieuBold: true }); }
  function noiQuyParas(text) { return D.paras(text || '', { dieuBold: true }); }

  function nguoi(S) { return (S.phanCong || []).filter(function (x) { return trim(x.hoTen) || trim(x.chucVu); }); }
  function pts(S) { return (S.pt || []).filter(function (x) { return trim(x.ten); }); }
  function areas(S) { return (S.khuVuc || []).filter(function (a) { return trim(a.ten); }); }
  function sdtLine(S) { return trim(S.chu.sdt) || trim(S.coSo.sdt); }

  /* 1. Bìa hồ sơ */
  function bia(S, R, V, list) {
    var b = [];
    if (trim(V.capTrenCoSo)) b.push(p(up(V.capTrenCoSo), { align: 'center', sz: 13, after: 0 }));
    b.push(p([{ t: up(S.coSo.ten) || 'TÊN CƠ SỞ', b: true }], { align: 'center', sz: 15, before: 12, after: 0 }));
    b.push(shortLine());
    for (var i = 0; i < 4; i++) b.push(p(''));
    b.push(p([{ t: 'HỒ SƠ', b: true }], { align: 'center', sz: 26, after: 6 }));
    b.push(p([{ t: 'QUẢN LÝ, THEO DÕI HOẠT ĐỘNG', b: true }], { align: 'center', sz: 16, after: 0 }));
    b.push(p([{ t: 'PHÒNG CHÁY, CHỮA CHÁY VÀ CỨU NẠN, CỨU HỘ', b: true }], { align: 'center', sz: 16, after: 12 }));
    for (var j = 0; j < 3; j++) b.push(p(''));
    var info = [['Tên cơ sở:', trim(S.coSo.ten)], ['Địa chỉ:', trim(S.coSo.diaChi)], ['Ngành nghề kinh doanh:', trim(S.coSo.nganh)],
      ['Người đứng đầu cơ sở:', trim(S.chu.hoTen)], ['Số điện thoại:', sdtLine(S)]];
    b.push(T(info.map(function (r) { return [{ c: r[0], b: true }, { c: r[1] || dots(40) }]; }), { widths: [3300, 5300], borders: false, center: true }));
    for (var k = 0; k < 5; k++) b.push(p(''));
    var dp = dateParts(S);
    b.push(p([{ t: 'Năm ' + (dp ? dp.y : '20....'), b: true }], { align: 'center', sz: 14 }));
    b.push(D.pageBreak());
    b.push(title('DANH MỤC TÀI LIỆU TRONG HỒ SƠ'));
    b.push(p(''));
    b.push(T([['STT', 'Tên tài liệu', 'Ghi chú']].concat(list.map(function (d, i) { return [{ c: String(i + 1), align: 'center' }, d.ten, '']; })),
      { widths: [800, 6528, 1800], header: true, sz: 13 }));
    return D.build(b.join(''), { title: 'Bìa hồ sơ PCCC', pageBorder: true });
  }

  /* 2. PC01 - Phiếu thông tin của cơ sở (theo Nghị định 347/2026/NĐ-CP) */
  function pc01(S, R, V) {
    var c = ENGINE.ctx(S), b = [];
    b.push(mauLabel('Mẫu số PC01'));
    b.push(p([{ t: 'CỘNG HÒA XÃ HỘI CHỦ NGHĨA VIỆT NAM', b: true }], { align: 'center', sz: 13, after: 0 }));
    b.push(p([{ t: 'Độc lập - Tự do - Hạnh phúc', b: true }], { align: 'center', sz: 14, after: 0 }));
    b.push(rule(4.9, 4.9));
    b.push(title('PHIẾU THÔNG TIN CỦA CƠ SỞ'));
    b.push(p('Kê khai lần đầu ☐ (*)        Cập nhật ☐ (**)', { align: 'center', sz: 13, after: 6 }));
    b.push(H('I. THÔNG TIN CHUNG', { first: 0 }));
    var I = [['1. Tên cơ sở: ', trim(S.coSo.ten)], ['2. Địa chỉ: ', trim(S.coSo.diaChi)], ['3. Ngành nghề, lĩnh vực hoạt động: ', trim(S.coSo.nganh)],
      ['4. Năm đưa vào hoạt động: ', trim(S.coSo.namHD)], ['5. Đơn vị quản lý, sử dụng: ', trim(S.coSo.ten)],
      ['6. Người đứng đầu, người đại diện theo pháp luật: ', trim(S.chu.hoTen) + (sdtLine(S) ? '; số điện thoại: ' + sdtLine(S) : '')],
      ['7. Cơ quan cấp trên quản lý trực tiếp (nếu có): ', trim(V.capTrenCoSo) || 'Không có'],
      ['8. Loại hình kinh tế: ', 'Nhà nước ☐   Tập thể ☐   Tư nhân ☐   Có vốn đầu tư nước ngoài ☐'],
      ['9. Thuộc danh mục cơ sở có nguy hiểm về cháy, nổ: ', 'Có ☐   Không ☐'],
      ['10. Thuộc danh mục dự án, công trình phải thẩm định thiết kế về phòng cháy và chữa cháy: ', 'Có ☐   Không ☐'],
      ['11. Thời điểm bắt đầu hoạt động: ', trim(S.coSo.namHD)]];
    I.forEach(function (r) { b.push(LB(r[0], r[1] || dots(40), { first: 0.5 })); });
    b.push(H('II. THÔNG TIN VỀ PHÒNG CHÁY, CHỮA CHÁY VÀ CỨU NẠN, CỨU HỘ', { first: 0 }));
    b.push(L('1. Văn bản pháp lý: văn bản thẩm định thiết kế về phòng cháy và chữa cháy (nếu có): ' + dots(25) + '; văn bản chấp thuận kết quả nghiệm thu về phòng cháy và chữa cháy (nếu có): ' + dots(25), { first: 0.5 }));
    var tongSan = num(S.ct.dtSan), tongXD = num(S.ct.dtXD);
    b.push(L('2. Quy mô, tính chất hoạt động: tổng diện tích sàn ' + (tongSan ? fmt(tongSan) + ' m²' : dots(10) + ' m²') + '; diện tích xây dựng ' + (tongXD ? fmt(tongXD) + ' m²' : dots(10) + ' m²') + '; số tầng: ' + (c.soTang ? n2(c.soTang) : dots(5)) + '; kết cấu: ' + (trim(S.ct.ketCau) || dots(20)) + '; số lối thoát nạn: ' + (c.soLoi != null ? n2(c.soLoi) : dots(5)) + '.', { first: 0.5 }));
    var ar = areas(S);
    b.push(T([['STT', 'Khu vực', 'Tầng', 'Diện tích (m²)', 'Công năng sử dụng']].concat(ar.map(function (a, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(a.ten), { c: String(a.tang || ''), align: 'center' }, { c: fmt(a.dt), align: 'center' }, (ENGINE.KIND[a.loai] || ENGINE.KIND.khac).use];
    })), { widths: [700, 3000, 900, 1500, 3028], header: true, sz: 12 }));
    b.push(L('Khu vực ngoài trời có hoạt động, quá trình nguy hiểm về cháy, nổ hoặc có chứa chất nguy hiểm về cháy, nổ: ' + (trim(S.nguyHiem.ngoaiTroi) || 'Không có.'), { first: 0.5, before: 3 }));
    b.push(L('3. Đường giao thông phục vụ chữa cháy: ' + (trim(S.giaoThong) || dots(40)) + (S.xeCCTiepCan === false ? ' (xe chữa cháy khó tiếp cận sát cơ sở).' : '.'), { first: 0.5 }));
    b.push(L('4. Nguồn nước phục vụ chữa cháy: ' + (trim(S.nuoc) || dots(40)) + '.', { first: 0.5 }));
    b.push(L('5. Hệ thống, phương tiện phòng cháy, chữa cháy và cứu nạn, cứu hộ:', { first: 0.5 }));
    b.push(L('5.1. Phương tiện phòng cháy, chữa cháy, cứu nạn, cứu hộ:', { first: 0.5 }));
    var P = pts(S);
    b.push(T([['STT', 'Chủng loại', 'Đơn vị tính', 'Số lượng', 'Vị trí bố trí', 'Ghi chú']].concat(P.map(function (x, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(x.ten), { c: trim(x.dvt) || 'Cái', align: 'center' }, { c: n2(num(x.sl) || 1), align: 'center' }, trim(x.viTri), trim(x.ghiChu)];
    })), { widths: [700, 2700, 1100, 1000, 2400, 1228], header: true, sz: 12 }));
    b.push(L('5.2. Hệ thống phòng cháy, chữa cháy:', { first: 0.5, before: 3 }));
    b.push(T([['STT', 'Hệ thống', 'Có/Không', 'Ghi chú'],
      [{ c: '1', align: 'center' }, 'Hệ thống báo cháy tự động', { c: S.heThong.baoChay ? 'Có' : 'Không', align: 'center' }, ''],
      [{ c: '2', align: 'center' }, 'Hệ thống chữa cháy tự động', { c: 'Không', align: 'center' }, ''],
      [{ c: '3', align: 'center' }, 'Hệ thống chữa cháy bằng nước (họng nước vách tường, trụ nước)', { c: dots(6), align: 'center' }, ''],
      [{ c: '4', align: 'center' }, 'Đèn chiếu sáng sự cố, chỉ dẫn thoát nạn', { c: S.heThong.denSuCo || S.heThong.chiDan ? 'Có' : 'Không', align: 'center' }, '']],
      { widths: [700, 5000, 1300, 2128], header: true, sz: 12 }));
    b.push(L('5.3. Phương tiện chữa cháy cơ giới: Không có.', { first: 0.5, before: 3 }));
    b.push(L('6. Lực lượng tại chỗ:', { first: 0.5 }));
    b.push(L('6.1. Đội phòng cháy, chữa cháy và cứu nạn, cứu hộ cơ sở: Không thành lập.', { first: 0.5 }));
    b.push(L('6.2. Tổng số người được phân công thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ: ' + (nguoi(S).length ? n2(nguoi(S).length) + ' người.' : dots(10)), { first: 0.5 }));
    b.push(signRow(null, 'NGƯỜI ĐỨNG ĐẦU CƠ SỞ', S.chu.hoTen, '(Ký, ghi rõ họ tên)'));
    b.push(D.pageBreak());
    b.push(title('CẬP NHẬT THÔNG TIN CỦA CƠ SỞ (**)'));
    b.push(L('Tên cơ sở: ' + (trim(S.coSo.ten) || dots(40)), { first: 0 }));
    b.push(L('Địa chỉ: ' + (trim(S.coSo.diaChi) || dots(40)), { first: 0 }));
    var rows = [['STT', 'Ngày, tháng, năm', 'Nội dung thay đổi', 'Họ tên, chữ ký người cập nhật', 'Ghi chú']];
    for (var i = 1; i <= 8; i++) rows.push([{ c: String(i), align: 'center' }, '', '', '', '']);
    b.push(T(rows, { widths: [700, 1600, 3500, 2100, 1228], header: true, sz: 12 }));
    b.push(signRow(null, 'ĐẠI DIỆN CƠ SỞ', '', '(Ký, ghi rõ họ tên)'));
    b.push(p([{ t: 'Ghi chú: ', b: true, i: true }, { t: '(*) Đánh dấu khi kê khai lần đầu; (**) đánh dấu khi cập nhật thông tin thay đổi. Đánh dấu "X" vào ô ☐ phù hợp.', i: true }], { sz: 12, align: 'both' }));
    return D.build(b.join(''), { title: 'PC01 Phiếu thông tin của cơ sở' });
  }

  /* 3. PC02 - Biên bản tự kiểm tra */
  function pc02(S, R, V) {
    var b = [];
    b.push(mauLabel('Mẫu số PC02'));
    b.push(coSoHeader(S, V, '', { noDate: true }));
    b.push(title('BIÊN BẢN TỰ KIỂM TRA', 'VỀ PHÒNG CHÁY, CHỮA CHÁY'));
    b.push(shortLine());
    b.push(L('Hồi ...... giờ ...... ngày ...... tháng ...... năm 20......, tại ' + (trim(S.coSo.ten) || dots(30)) + ', địa chỉ: ' + (trim(S.coSo.diaChi) || dots(30)) + '.'));
    b.push(H('I. THÀNH PHẦN KIỂM TRA'));
    b.push(L('1. Ông (bà): ' + dots(40) + ' Chức vụ: ' + dots(20)));
    b.push(L('2. Ông (bà): ' + dots(40) + ' Chức vụ: ' + dots(20)));
    b.push(H('II. NỘI DUNG, KẾT QUẢ KIỂM TRA'));
    var P = pts(S).map(function (x) { return trim(x.ten) + ' (' + n2(num(x.sl) || 1) + (trim(x.viTri) ? ', ' + trim(x.viTri) : '') + ')'; });
    var items = ['Hồ sơ quản lý, theo dõi hoạt động phòng cháy, chữa cháy và cứu nạn, cứu hộ',
      'Nội quy, tiêu lệnh, biển cấm, biển báo, chỉ dẫn về phòng cháy, chữa cháy',
      'Việc quản lý nguồn lửa, nguồn nhiệt, chất dễ cháy, nổ',
      'Hệ thống điện, thiết bị sử dụng điện',
      'Lối thoát nạn, đường thoát nạn, cửa thoát nạn' + (trim(S.thoatNan.loiChinh) ? ' (' + trim(S.thoatNan.loiChinh) + (trim(S.thoatNan.loiPhu) ? '; ' + trim(S.thoatNan.loiPhu) : '') + ')' : ''),
      'Phương tiện phòng cháy, chữa cháy: ' + (P.length ? P.join('; ') : dots(30)),
      'Nguồn nước phục vụ chữa cháy' + (trim(S.nuoc) ? ' (' + trim(S.nuoc) + ')' : ''),
      'Đường giao thông, bãi đỗ cho xe chữa cháy',
      'Việc thực tập phương án chữa cháy, cứu nạn, cứu hộ',
      'Việc khắc phục tồn tại, thiếu sót của lần kiểm tra trước'];
    b.push(T([['STT', 'Nội dung kiểm tra', 'Kết quả', 'Ghi chú']].concat(items.map(function (it, i) {
      return [{ c: String(i + 1), align: 'center' }, it, { c: '☐ Bảo đảm\n☐ Chưa bảo đảm', align: 'left' }, ''];
    })), { widths: [650, 5200, 1900, 1378], header: true, sz: 12 }));
    b.push(H('III. TỒN TẠI, THIẾU SÓT VÀ THỜI HẠN KHẮC PHỤC', { before: 6 }));
    for (var i = 0; i < 4; i++) b.push(L(dots(110), { first: 0 }));
    b.push(L('Biên bản lập xong hồi ...... giờ ...... cùng ngày, đã đọc cho những người có tên trên cùng nghe và thống nhất ký tên.'));
    var sL = [p([{ t: 'NGƯỜI KIỂM TRA', b: true }], { align: 'center', after: 0 }), p([{ t: '(Ký, ghi rõ họ tên)', i: true }], { align: 'center', sz: 13 })];
    b.push(signRow(sL, 'NGƯỜI ĐỨNG ĐẦU CƠ SỞ', S.chu.hoTen, '(Ký, ghi rõ họ tên)'));
    return D.build(b.join(''), { title: 'PC02 Biên bản tự kiểm tra' });
  }

  /* 4. PC04 - Báo cáo kết quả thực hiện */
  function pc04(S, R, V) {
    var b = [];
    b.push(mauLabel('Mẫu số PC04'));
    b.push(coSoHeader(S, V, '', {}));
    b.push(title('BÁO CÁO', 'Kết quả thực hiện công tác phòng cháy, chữa cháy, cứu nạn, cứu hộ'));
    b.push(p('(☐ 6 tháng đầu năm   ☐ 6 tháng cuối năm   năm 20......)', { align: 'center', i: true, sz: 13, after: 0 }));
    b.push(shortLine());
    b.push(p([{ t: 'Kính gửi: ' }, { t: trim(V.ubnd) || 'Ủy ban nhân dân xã Bình Mỹ' }, { t: '; ' }, { t: trim(V.donVi) ? cap1(V.donVi) : 'Công an xã Bình Mỹ' }, { t: '.' }], { align: 'center', after: 6 }));
    b.push(H('I. THÔNG TIN CƠ SỞ'));
    b.push(L('Tên cơ sở: ' + (trim(S.coSo.ten) || dots(40)) + '; địa chỉ: ' + (trim(S.coSo.diaChi) || dots(30)) + '; người đứng đầu: ' + (trim(S.chu.hoTen) || dots(25)) + '; điện thoại: ' + (sdtLine(S) || dots(15)) + '.'));
    b.push(H('II. KẾT QUẢ THỰC HIỆN'));
    var P = pts(S).map(function (x) { return trim(x.ten) + ': ' + n2(num(x.sl) || 1); });
    var sec = [['1. Việc thực hiện trách nhiệm phòng cháy, chữa cháy, cứu nạn, cứu hộ của người đứng đầu cơ sở', 'Ban hành nội quy, quyết định phân công người thực hiện nhiệm vụ; phổ biến kiến thức cho người làm việc tại cơ sở: ' + dots(40)],
      ['2. Kết quả tự kiểm tra định kỳ', 'Số lần tự kiểm tra: ......; tồn tại phát hiện: ' + dots(40)],
      ['3. Việc bảo quản, bảo dưỡng phương tiện phòng cháy, chữa cháy, cứu nạn, cứu hộ', 'Phương tiện hiện có: ' + (P.join('; ') || dots(30)) + '. Tình trạng, kết quả bảo dưỡng: ' + dots(40)],
      ['4. Việc mua bảo hiểm cháy, nổ bắt buộc', '☐ Thuộc diện phải mua: đã mua ☐ / chưa mua ☐      ☐ Không thuộc diện phải mua'],
      ['5. Sơ hở, thiếu sót, vi phạm và thời hạn khắc phục', dots(80)],
      ['6. Kết quả thực tập phương án chữa cháy, cứu nạn, cứu hộ', 'Thời gian: ......; tình huống: ' + dots(30) + '; số người tham gia: ......'],
      ['7. Kết quả thực hiện kiến nghị của cơ quan có thẩm quyền', dots(80)]];
    sec.forEach(function (s) { b.push(p([{ t: s[0], b: true }], { align: 'both', first: 1, after: 0, keepNext: true })); b.push(L(s[1])); });
    b.push(H('III. ĐỀ XUẤT, KIẾN NGHỊ'));
    b.push(L(dots(110), { first: 0 }));
    b.push(L(dots(110), { first: 0 }));
    b.push(signRow(noiNhan(['Như trên', 'Lưu hồ sơ']), 'NGƯỜI ĐỨNG ĐẦU CƠ SỞ', S.chu.hoTen, '(Ký, ghi rõ họ tên)'));
    return D.build(b.join(''), { title: 'PC04 Báo cáo kết quả thực hiện' });
  }
  function cap1(s) { s = trim(s).toLocaleLowerCase('vi'); return s.charAt(0).toLocaleUpperCase('vi') + s.slice(1).replace(/xã ([a-zà-ỹ])/g, function (m, x) { return 'xã ' + x.toLocaleUpperCase('vi'); }).replace(/(bình) (mỹ)/i, 'Bình Mỹ'); }

  function canCu(V) {
    return String(V.canCu || '').split('\n').map(trim).filter(Boolean).map(function (l) { return p([{ t: l, i: true }], { align: 'both', first: 1, after: 2 }); }).join('');
  }

  /* 5. Quyết định phân công */
  function qdPhanCong(S, R, V) {
    var kh = kyHieu(S), b = [], N = nguoi(S);
    var cd = up(S.chu.chucDanh) || 'CHỦ CƠ SỞ';
    b.push(coSoHeader(S, V, '01/QĐ-' + kh));
    b.push(title('QUYẾT ĐỊNH', 'Về việc phân công người thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ tại cơ sở'));
    b.push(shortLine());
    b.push(p([{ t: cd + ' ' + (up(S.coSo.ten) || ''), b: true }], { align: 'center', after: 6 }));
    b.push(canCu(V));
    b.push(p([{ t: 'Căn cứ tình hình thực tế của cơ sở.', i: true }], { align: 'both', first: 1, after: 6 }));
    b.push(p([{ t: 'QUYẾT ĐỊNH:', b: true }], { align: 'center', after: 6 }));
    b.push(p([{ t: 'Điều 1. ', b: true }, { t: 'Phân công ' + n2(N.length || 1) + ' người có tên trong danh sách kèm theo Quyết định này thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ tại ' + (trim(S.coSo.ten) || 'cơ sở') + '.' }], { align: 'both', first: 1 }));
    b.push(p([{ t: 'Điều 2. ', b: true }, { t: 'Người được phân công có trách nhiệm:' }], { align: 'both', first: 1 }));
    ['Tham mưu cho chủ cơ sở xây dựng, ban hành và tổ chức thực hiện nội quy, quy định về phòng cháy, chữa cháy và cứu nạn, cứu hộ tại cơ sở.',
      'Thường xuyên kiểm tra, nhắc nhở việc chấp hành nội quy; phát hiện và báo cáo chủ cơ sở khắc phục kịp thời các sơ hở, thiếu sót về phòng cháy, chữa cháy.',
      'Quản lý, kiểm tra, bảo quản phương tiện phòng cháy, chữa cháy và cứu nạn, cứu hộ; ghi chép sổ theo dõi phương tiện.',
      'Tham gia xây dựng, thực tập phương án chữa cháy, cứu nạn, cứu hộ của cơ sở; trực tiếp chỉ huy, tổ chức chữa cháy, cứu nạn, cứu hộ ban đầu khi xảy ra sự cố.',
      'Tham gia bồi dưỡng, huấn luyện nghiệp vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ theo quy định.'].forEach(function (t) { b.push(L('- ' + t)); });
    b.push(p([{ t: 'Điều 3. ', b: true }, { t: 'Quyết định này có hiệu lực kể từ ngày ký. Những người có tên tại Điều 1 chịu trách nhiệm thi hành Quyết định này./.' }], { align: 'both', first: 1, after: 8 }));
    b.push(signRow(noiNhan(['Như Điều 3', trim(V.ubnd) || 'UBND xã Bình Mỹ', trim(V.cax) || 'Công an xã Bình Mỹ', 'Lưu hồ sơ']), cd, S.chu.hoTen));
    b.push(D.pageBreak());
    b.push(p([{ t: 'DANH SÁCH', b: true }], { align: 'center', after: 0 }));
    b.push(p([{ t: 'Người được phân công thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ', b: true }], { align: 'center', after: 0 }));
    b.push(p([{ t: '(Kèm theo Quyết định số 01/QĐ-' + kh + ' ngày ' + ngayNgan(S) + ' của ' + (trim(S.chu.chucDanh) ? cap1(S.chu.chucDanh) : 'Chủ cơ sở') + ' ' + trim(S.coSo.ten) + ')', i: true }], { align: 'center', sz: 13, after: 8 }));
    var rows = [['STT', 'Họ và tên', 'Năm sinh', 'Số căn cước', 'Chức vụ, quan hệ với chủ cơ sở', 'Nhiệm vụ được phân công']];
    (N.length ? N : [{}]).forEach(function (x, i) {
      rows.push([{ c: String(i + 1), align: 'center' }, trim(x.hoTen), { c: trim(x.namSinh), align: 'center' }, { c: trim(x.canCuoc), align: 'center' }, trim(x.chucVu), trim(x.nhiemVu) || (i === 0 ? 'Chỉ huy chữa cháy, cứu nạn, cứu hộ tại chỗ' : 'Thông tin liên lạc, hướng dẫn thoát nạn, chữa cháy ban đầu')]);
    });
    b.push(T(rows, { widths: [600, 1950, 850, 1850, 1650, 2228], header: true, sz: 12 }));
    return D.build(b.join(''), { title: 'Quyết định phân công' });
  }

  /* 6. Quyết định ban hành nội quy */
  function qdNoiQuy(S, R, V) {
    var kh = kyHieu(S), b = [];
    var cd = up(S.chu.chucDanh) || 'CHỦ CƠ SỞ';
    b.push(coSoHeader(S, V, '02/QĐ-' + kh));
    b.push(title('QUYẾT ĐỊNH', 'Về việc ban hành Nội quy phòng cháy, chữa cháy và cứu nạn, cứu hộ; Nội quy sử dụng điện'));
    b.push(shortLine());
    b.push(p([{ t: cd + ' ' + (up(S.coSo.ten) || ''), b: true }], { align: 'center', after: 6 }));
    b.push(canCu(V));
    b.push(p([{ t: 'Căn cứ tình hình thực tế của cơ sở.', i: true }], { align: 'both', first: 1, after: 6 }));
    b.push(p([{ t: 'QUYẾT ĐỊNH:', b: true }], { align: 'center', after: 6 }));
    b.push(p([{ t: 'Điều 1. ', b: true }, { t: 'Ban hành kèm theo Quyết định này Nội quy phòng cháy, chữa cháy và cứu nạn, cứu hộ và Nội quy sử dụng điện của ' + (trim(S.coSo.ten) || 'cơ sở') + '.' }], { align: 'both', first: 1 }));
    b.push(p([{ t: 'Điều 2. ', b: true }, { t: 'Quyết định này có hiệu lực kể từ ngày ký.' }], { align: 'both', first: 1 }));
    b.push(p([{ t: 'Điều 3. ', b: true }, { t: 'Người được phân công thực hiện nhiệm vụ phòng cháy, chữa cháy và cứu nạn, cứu hộ, người làm việc, thành viên gia đình và mọi người đến cơ sở có trách nhiệm thi hành Quyết định này./.' }], { align: 'both', first: 1, after: 8 }));
    b.push(signRow(noiNhan(['Như Điều 3', trim(V.ubnd) || 'UBND xã Bình Mỹ', trim(V.cax) || 'Công an xã Bình Mỹ', 'Lưu hồ sơ']), cd, S.chu.hoTen));
    return D.build(b.join(''), { title: 'Quyết định ban hành nội quy' });
  }

  function noiQuyDoc(S, R, V, tieuDe, text, ten) {
    var kh = kyHieu(S), b = [];
    var cd = up(S.chu.chucDanh) || 'CHỦ CƠ SỞ';
    b.push(coSoHeader(S, V, ''));
    b.push(title(tieuDe));
    b.push(p([{ t: '(Ban hành kèm theo Quyết định số 02/QĐ-' + kh + ' ngày ' + ngayNgan(S) + ' của ' + (trim(S.chu.chucDanh) ? cap1(S.chu.chucDanh) : 'Chủ cơ sở') + ' ' + trim(S.coSo.ten) + ')', i: true }], { align: 'center', sz: 13 }));
    b.push(shortLine());
    b.push(noiQuyParas(text));
    b.push(signRow(null, cd, S.chu.hoTen));
    return D.build(b.join(''), { title: ten });
  }

  /* 9. Sổ theo dõi phương tiện */
  function soTheoDoi(S, R, V) {
    var b = [], P = pts(S);
    b.push(p([{ t: up(S.coSo.ten) || 'TÊN CƠ SỞ', b: true }], { align: 'center', sz: 14, after: 0 }));
    b.push(p('', { borderBottom: true, left: 10, right: 10, after: 30, line: 0.6 }));
    b.push(p([{ t: 'SỔ THEO DÕI', b: true }], { align: 'center', sz: 26, after: 6 }));
    b.push(p([{ t: 'PHƯƠNG TIỆN PHÒNG CHÁY, CHỮA CHÁY VÀ CỨU NẠN, CỨU HỘ', b: true }], { align: 'center', sz: 16, after: 30 }));
    b.push(T([[{ c: 'Địa chỉ:', b: true }, trim(S.coSo.diaChi) || dots(50)], [{ c: 'Người đứng đầu cơ sở:', b: true }, trim(S.chu.hoTen) || dots(50)],
      [{ c: 'Người theo dõi:', b: true }, trim((nguoi(S)[0] || {}).hoTen) || dots(50)]], { widths: [3200, 7000], borders: false, center: true }));
    var dp = dateParts(S);
    b.push(p([{ t: 'Năm ' + (dp ? dp.y : '20....'), b: true }], { align: 'center', before: 40 }));
    b.push(D.pageBreak());
    b.push(title('I. THỐNG KÊ PHƯƠNG TIỆN HIỆN CÓ'));
    b.push(p(''));
    b.push(T([['STT', 'Tên phương tiện', 'Đơn vị tính', 'Số lượng', 'Vị trí bố trí', 'Ngày đưa vào sử dụng', 'Ghi chú']].concat(P.map(function (x, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(x.ten), { c: trim(x.dvt) || 'Cái', align: 'center' }, { c: n2(num(x.sl) || 1), align: 'center' }, trim(x.viTri), '', trim(x.ghiChu)];
    })), { widths: [700, 3800, 1300, 1100, 3200, 2200, 1986], header: true, sz: 12 }));
    b.push(D.pageBreak());
    b.push(title('II. THEO DÕI KIỂM TRA, BẢO QUẢN, BẢO DƯỠNG PHƯƠNG TIỆN'));
    b.push(p(''));
    var rows = [['STT', 'Ngày, tháng, năm', 'Tên phương tiện', 'Vị trí', 'Nội dung kiểm tra, bảo dưỡng', 'Tình trạng phương tiện', 'Người kiểm tra (ký, ghi rõ họ tên)', 'Ghi chú']];
    for (var i = 1; i <= Math.max(14, P.length + 8); i++) rows.push([{ c: String(i), align: 'center' }, '', i <= P.length ? trim(P[i - 1].ten) : '', i <= P.length ? trim(P[i - 1].viTri) : '', '', '', '', '']);
    b.push(T(rows, { widths: [600, 1500, 2600, 1800, 2900, 1700, 2000, 1186], header: true, sz: 12 }));
    return D.build(b.join(''), { title: 'Sổ theo dõi phương tiện PCCC', landscape: true });
  }

  /* 10. Phiếu thống kê phương tiện */
  function thongKe(S, R, V) {
    var b = [], P = pts(S);
    b.push(coSoHeader(S, V, ''));
    b.push(title('PHIẾU THỐNG KÊ', 'PHƯƠNG TIỆN PHÒNG CHÁY, CHỮA CHÁY VÀ CỨU NẠN, CỨU HỘ'));
    b.push(shortLine());
    b.push(L('Tên cơ sở: ' + (trim(S.coSo.ten) || dots(40)), { first: 0 }));
    b.push(L('Địa chỉ: ' + (trim(S.coSo.diaChi) || dots(40)), { first: 0 }));
    b.push(T([['STT', 'Tên phương tiện', 'Đơn vị tính', 'Số lượng', 'Vị trí bố trí', 'Tình trạng', 'Ghi chú']].concat(P.map(function (x, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(x.ten), { c: trim(x.dvt) || 'Cái', align: 'center' }, { c: n2(num(x.sl) || 1), align: 'center' }, trim(x.viTri), trim(x.tinhTrang) || 'Sử dụng được', trim(x.ghiChu)];
    })).concat(P.length ? [] : [[{ c: '1', align: 'center' }, '', '', '', '', '', '']]), { widths: [600, 2700, 900, 900, 2000, 1200, 828], header: true, sz: 12 }));
    var tong = P.reduce(function (s, x) { return s + (num(x.sl) || 1); }, 0);
    b.push(L('Tổng số: ' + n2(P.length) + ' loại phương tiện, ' + n2(tong) + ' đơn vị.', { first: 0, before: 3 }));
    b.push(L('Thông tin trên khớp với mục 5 Phiếu thông tin của cơ sở (Mẫu PC01) và mục II Phương án chữa cháy, cứu nạn, cứu hộ (Mẫu PC06).', { first: 0, i: true, sz: 13 }));
    b.push(signRow(null, 'NGƯỜI ĐỨNG ĐẦU CƠ SỞ', S.chu.hoTen, '(Ký, ghi rõ họ tên)'));
    return D.build(b.join(''), { title: 'Phiếu thống kê phương tiện' });
  }

  /* 11. PC06 - Phương án chữa cháy, cứu nạn, cứu hộ của cơ sở */
  function pc06(S, R, V) {
    var c = ENGINE.ctx(S), b = [];
    var cd = up(S.chu.chucDanh) || 'CHỦ CƠ SỞ';
    b.push(mauLabel('Mẫu số PC06'));
    var duyet = [p([{ t: 'PHÊ DUYỆT', b: true }], { align: 'center', after: 0 }), p('Ngày ...... tháng ...... năm 20......', { align: 'center', i: true, sz: 13, after: 0 }),
      p([{ t: cd, b: true }], { align: 'center', after: 0 }), p([{ t: '(Ký, ghi rõ họ tên)', i: true }], { align: 'center', sz: 13, after: 0 }), p(''), p(''), p(''),
      p([{ t: trim(S.chu.hoTen), b: true }], { align: 'center' })];
    b.push(T([[{ c: duyet, valign: 'top' }, { c: [p('')] }]], { widths: [4300, TW - 4300], borders: false }));
    b.push(p([{ t: 'PHƯƠNG ÁN CHỮA CHÁY, CỨU NẠN, CỨU HỘ CỦA CƠ SỞ', b: true }], { align: 'center', sz: 15, before: 12, after: 0 }));
    b.push(p([{ t: 'Tên cơ sở: ' + (trim(S.coSo.ten) || dots(30)), b: true }], { align: 'center', after: 0 }));
    b.push(p('Địa chỉ: ' + (trim(S.coSo.diaChi) || dots(40)), { align: 'center', after: 0 }));
    b.push(p('Điện thoại: ' + (sdtLine(S) || dots(20)), { align: 'center' }));
    b.push(shortLine());

    b.push(H('I. THÔNG TIN CHUNG VỀ CƠ SỞ', { first: 0 }));
    b.push(L('1. Tên cơ sở: ' + (trim(S.coSo.ten) || dots(30)) + '; ngành nghề: ' + (trim(S.coSo.nganh) || dots(20)) + '; người đứng đầu: ' + (trim(S.chu.hoTen) || dots(20)) + (sdtLine(S) ? ', điện thoại: ' + sdtLine(S) : '') + '.'));
    b.push(L('2. Vị trí, giao thông, công trình liền kề: ' + (trim(S.giaoThong) || dots(30)) + (S.xeCCTiepCan === false ? ' (xe chữa cháy khó tiếp cận sát cơ sở)' : '') + '. Công trình liền kề: ' + (trim(S.lienKe) || dots(30)) + '.'));
    b.push(L('3. Nguồn nước phục vụ chữa cháy: ' + (trim(S.nuoc) || dots(30)) + '.'));

    b.push(H('II. LỰC LƯỢNG, PHƯƠNG TIỆN CHỮA CHÁY, CỨU NẠN, CỨU HỘ TẠI CHỖ', { first: 0 }));
    b.push(L('1. Lực lượng tại chỗ: cơ sở không thành lập đội phòng cháy, chữa cháy và cứu nạn, cứu hộ cơ sở; phân công ' + n2(nguoi(S).length) + ' người thực hiện nhiệm vụ (theo Quyết định số 01/QĐ-' + kyHieu(S) + '). Số người thường xuyên có mặt: ban ngày khoảng ' + (c.lamViec != null ? n2(c.lamViec) : '....') + ' người; ban đêm ' + (c.nguLai != null ? n2(c.nguLai) : '....') + ' người.'));
    var N = nguoi(S);
    b.push(T([['STT', 'Họ và tên', 'Chức vụ, quan hệ', 'Nhiệm vụ']].concat((N.length ? N : [{}]).map(function (x, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(x.hoTen), trim(x.chucVu), trim(x.nhiemVu) || (i === 0 ? 'Chỉ huy chữa cháy, cứu nạn, cứu hộ tại chỗ' : 'Thông tin liên lạc, hướng dẫn thoát nạn, chữa cháy ban đầu')];
    })), { widths: [700, 2800, 2200, 3428], header: true, sz: 12 }));
    b.push(L('2. Phương tiện chữa cháy, cứu nạn, cứu hộ tại chỗ:', { before: 3 }));
    var P = pts(S);
    b.push(T([['STT', 'Tên phương tiện', 'Số lượng', 'Vị trí bố trí']].concat(P.map(function (x, i) {
      return [{ c: String(i + 1), align: 'center' }, trim(x.ten), { c: n2(num(x.sl) || 1), align: 'center' }, trim(x.viTri)];
    })).concat(P.length ? [] : [[{ c: '1', align: 'center' }, '', '', '']]), { widths: [700, 4200, 1200, 3028], header: true, sz: 12 }));
    var cc = [];
    if (c.binhBot) cc.push('bột chữa cháy'); if (c.binhCO2) cc.push('khí CO2'); if (c.coNuoc) cc.push('nước'); if (c.chan) cc.push('chăn chiên');
    b.push(L('3. Chất chữa cháy hiện có: ' + (cc.length ? cc.join(', ') : dots(30)) + '.', { before: 3 }));

    b.push(H('III. TÍNH CHẤT, ĐẶC ĐIỂM NGUY HIỂM VỀ CHÁY, NỔ, ĐỘC', { first: 0 }));
    b.push(H('1. Đánh giá theo công năng sử dụng'));
    var sub = function (t) { b.push(p([{ t: t, i: true }], { align: 'both', first: 1, after: 2, keepNext: true })); };
    b.push(H('a) Đối với công năng sản xuất, kinh doanh'));
    if (R.a_QuyMo === 'Không có.' && R.a_DacDiem === 'Không có.') b.push(L('Không có.'));
    else { sub('- Quy mô, đặc điểm kiến trúc, xây dựng:'); b.push(multi(R.a_QuyMo)); sub('- Đặc điểm nguy hiểm cháy, nổ:'); b.push(multi(R.a_DacDiem)); sub('- Nguồn nhiệt có khả năng gây cháy:'); b.push(multi(R.a_NguonNhiet)); }
    b.push(H('b) Đối với công năng để ở'));
    if (R.b_QuyMo === 'Không có.' && R.b_DacDiem === 'Không có.') b.push(L('Không có.'));
    else { sub('- Quy mô, đặc điểm kiến trúc, xây dựng:'); b.push(multi(R.b_QuyMo)); sub('- Đặc điểm nguy hiểm cháy, nổ:'); b.push(multi(R.b_DacDiem)); sub('- Nguồn nhiệt có khả năng gây cháy:'); b.push(multi(R.b_NguonNhiet)); }
    [['c', 'c) Đối với công năng kho bãi'], ['d', 'd) Đối với công năng gara, bãi để xe'], ['dd', 'đ) Đối với công năng văn phòng, trường học'], ['e', 'e) Đối với công năng dịch vụ'], ['g', 'g) Đối với công năng khác']].forEach(function (g) {
      b.push(H(g[1])); b.push(multi(R[g[0] + '_All']));
    });
    b.push(H('2. Sơ đồ mặt bằng tổng thể của cơ sở'));
    b.push(L('(Kèm theo phương án: sơ đồ thể hiện các khu vực, lối thoát nạn, vị trí cầu dao tổng' + (c.cauDao ? ' (' + c.cauDao + ')' : '') + ', vị trí bố trí phương tiện chữa cháy và nguồn nước.)', { i: true }));
    b.push(H('3. Những vấn đề cần lưu ý khi chữa cháy, cứu nạn, cứu hộ'));
    b.push(LB('a) Chất, hàng hóa kỵ nước: ', R.KyNuoc));
    b.push(LB('b) Khu vực dễ sinh khói, khí độc: ', R.KhoiDoc));
    b.push(LB('c) Khu vực có người khó tiếp cận khi cứu nạn: ', R.KhoTiepCan));
    b.push(LB('d) Khu vực có nguy cơ hình thành môi trường nguy hiểm nổ: ', R.NguyCoNo));

    b.push(H('IV. SỐ ĐIỆN THOẠI CẦN BÁO KHI CÓ CHÁY, TAI NẠN, SỰ CỐ', { first: 0 }));
    var tel = [['STT', 'Cơ quan, đơn vị', 'Số điện thoại'], [{ c: '1', align: 'center' }, 'Cảnh sát phòng cháy, chữa cháy và cứu nạn, cứu hộ', { c: '114', align: 'center', b: true }],
      [{ c: '2', align: 'center' }, 'Cấp cứu y tế', { c: '115', align: 'center', b: true }], [{ c: '3', align: 'center' }, 'Công an (cảnh sát 113)', { c: '113', align: 'center', b: true }],
      [{ c: '4', align: 'center' }, trim(V.cax) || 'Công an xã Bình Mỹ', { c: trim(V.sdtCax) || dots(15), align: 'center' }],
      [{ c: '5', align: 'center' }, trim(V.ubnd) || 'UBND xã Bình Mỹ', { c: trim(V.sdtUbnd) || dots(15), align: 'center' }],
      [{ c: '6', align: 'center' }, trim(V.dienLuc) || 'Điện lực', { c: trim(V.sdtDienLuc) || dots(15), align: 'center' }]];
    b.push(T(tel, { widths: [700, 5928, 2500], header: true, sz: 13 }));

    b.push(H('V. GIẢ ĐỊNH TÌNH HUỐNG CHÁY, TAI NẠN, SỰ CỐ VÀ TỔ CHỨC XỬ LÝ', { first: 0, before: 6 }));
    b.push(H('1. Tình huống cháy'));
    [1, 2].forEach(function (n) {
      var k = 'TH' + n + '_';
      b.push(H(R[k + 'Ten'] || ('1.' + n + '. Tình huống ' + n)));
      b.push(H('a) Giả định tình huống cháy'));
      b.push(multi(R[k + 'GiaDinh']));
      b.push(H('b) Nhiệm vụ của lực lượng tại chỗ'));
      b.push(p([{ t: '- Nhiệm vụ của người chỉ huy chữa cháy tại cơ sở:', i: true }], { align: 'both', first: 1, after: 2, keepNext: true }));
      b.push(multi(R[k + 'ChiHuy']));
      [['SL_TT', 'ThongTin', 'Nhiệm vụ thông tin liên lạc'], ['SL_CN', 'CuuNan', 'Nhiệm vụ cứu nạn và hướng dẫn thoát nạn'], ['SL_TS', 'TaiSan', 'Nhiệm vụ di chuyển, bảo vệ tài sản'], ['SL_CC', 'ChuaChay', 'Nhiệm vụ chữa cháy']].forEach(function (g) {
        b.push(p([{ t: '- ' + g[2] + ', gồm ' + (R[k + g[0]] || '...') + ':', i: true }], { align: 'both', first: 1, after: 2, keepNext: true }));
        b.push(multi(R[k + g[1]]));
      });
    });
    b.push(H('2. Tình huống tai nạn, sự cố'));
    b.push(H(R.TN_Loai || '2.1. Tình huống tai nạn, sự cố'));
    b.push(H('a) Giả định tình huống'));
    b.push(multi(R.TN_GiaDinh));
    b.push(H('b) Tổ chức cứu nạn, cứu hộ'));
    b.push(multi(R.TN_XuLy));

    b.push(H('VI. BỔ SUNG, CHỈNH LÝ PHƯƠNG ÁN', { first: 0, before: 6 }));
    var r1 = [['STT', 'Ngày, tháng, năm', 'Nội dung bổ sung, chỉnh lý', 'Người chỉnh lý (ký, ghi rõ họ tên)', 'Người phê duyệt (ký, ghi rõ họ tên)']];
    for (var i = 1; i <= 4; i++) r1.push([{ c: String(i), align: 'center' }, '', '', '', '']);
    b.push(T(r1, { widths: [600, 1500, 3328, 1850, 1850], header: true, sz: 12 }));
    b.push(H('VII. THEO DÕI THỰC TẬP PHƯƠNG ÁN', { first: 0, before: 6 }));
    var r2 = [['STT', 'Ngày, tháng, năm', 'Tình huống thực tập', 'Số người tham gia', 'Nhận xét, đánh giá', 'Người phê duyệt (ký)']];
    for (var j = 1; j <= 4; j++) r2.push([{ c: String(j), align: 'center' }, '', '', '', '', '']);
    b.push(T(r2, { widths: [600, 1400, 2500, 1100, 2228, 1300], header: true, sz: 12 }));
    return D.build(b.join(''), { title: 'PC06 Phương án chữa cháy, cứu nạn, cứu hộ' });
  }

  /* 12. Văn bản kiến nghị của Công an xã */
  function kienNghiDoc(S, R, V) {
    var b = [];
    var lines = [{ t: up(V.capTren) || 'CÔNG AN TỈNH NINH BÌNH', b: false }, { t: up(V.cax) || 'CÔNG AN XÃ BÌNH MỸ', b: true }];
    b.push(header(lines, true, '         /' + (trim(V.kyHieuCax) || 'CAX'), S, V, { trichYeu: 'V/v kiến nghị bảo đảm an toàn phòng cháy, chữa cháy và cứu nạn, cứu hộ tại cơ sở' }));
    b.push(p(''));
    b.push(p([{ t: 'Kính gửi: ' }, { t: (trim(S.chu.hoTen) ? 'Ông (bà) ' + trim(S.chu.hoTen) + ', chủ cơ sở ' : 'Chủ cơ sở ') + (trim(S.coSo.ten) || dots(30)) + '.' }], { align: 'center', after: 6 }));
    b.push(L('Qua khảo sát, hướng dẫn công tác phòng cháy, chữa cháy và cứu nạn, cứu hộ tại ' + (trim(S.coSo.ten) || 'cơ sở') + ' (địa chỉ: ' + (trim(S.coSo.diaChi) || dots(30)) + ') ngày ' + ngayNgan(S) + ', ' + (trim(V.cax) || 'Công an xã Bình Mỹ') + ' đề nghị cơ sở thực hiện các nội dung sau:'));
    (R.KienNghi || []).forEach(function (k) {
      b.push(p([{ t: '- ' }, { t: trim(k.chuDe) ? trim(k.chuDe) + ': ' : '', b: true }, { t: trim(k.noiDung) }], { align: 'both', first: 1, after: 3 }));
    });
    b.push(L('Đề nghị chủ cơ sở tổ chức thực hiện các nội dung trên; kết quả khắc phục thông báo về ' + (trim(V.cax) || 'Công an xã Bình Mỹ') + (trim(V.sdtCax) ? ' (số điện thoại: ' + trim(V.sdtCax) + ')' : '') + ' để theo dõi, hướng dẫn./.', { after: 8 }));
    b.push(signRow(noiNhan(['Như trên', trim(V.ubnd) || 'UBND xã Bình Mỹ', 'Lưu: hồ sơ cơ sở']), trim(V.nguoiKyCax) || 'TRƯỞNG CÔNG AN XÃ', trim(V.hoTenKyCax)));
    return D.build(b.join(''), { title: 'Kiến nghị của Công an xã' });
  }

  /* Danh sách văn bản */
  var LIST = [
    { id: 'bia', file: '01_Bia_ho_so.docx', ten: 'Bìa hồ sơ và danh mục tài liệu', fn: null },
    { id: 'pc01', file: '02_PC01_Phieu_thong_tin_co_so.docx', ten: 'Phiếu thông tin của cơ sở (Mẫu PC01)', fn: pc01 },
    { id: 'pc02', file: '03_PC02_Bien_ban_tu_kiem_tra.docx', ten: 'Biên bản tự kiểm tra về phòng cháy, chữa cháy (Mẫu PC02)', fn: pc02 },
    { id: 'pc04', file: '04_PC04_Bao_cao_ket_qua.docx', ten: 'Báo cáo kết quả thực hiện công tác PCCC và CNCH (Mẫu PC04)', fn: pc04 },
    { id: 'qdpc', file: '05_QD_phan_cong.docx', ten: 'Quyết định phân công người thực hiện nhiệm vụ PCCC và CNCH, kèm danh sách', fn: qdPhanCong },
    { id: 'qdnq', file: '06_QD_ban_hanh_noi_quy.docx', ten: 'Quyết định ban hành Nội quy PCCC và CNCH, Nội quy sử dụng điện', fn: qdNoiQuy },
    { id: 'nqpc', file: '07_Noi_quy_PCCC_va_CNCH.docx', ten: 'Nội quy phòng cháy, chữa cháy và cứu nạn, cứu hộ', fn: function (S, R, V) { return noiQuyDoc(S, R, V, 'NỘI QUY PHÒNG CHÁY, CHỮA CHÁY VÀ CỨU NẠN, CỨU HỘ', R.NoiQuyPCCC, 'Nội quy PCCC và CNCH'); } },
    { id: 'nqd', file: '08_Noi_quy_su_dung_dien.docx', ten: 'Nội quy sử dụng điện', fn: function (S, R, V) { return noiQuyDoc(S, R, V, 'NỘI QUY SỬ DỤNG ĐIỆN', R.NoiQuyDien, 'Nội quy sử dụng điện'); } },
    { id: 'so', file: '09_So_theo_doi_phuong_tien.docx', ten: 'Sổ theo dõi phương tiện phòng cháy, chữa cháy và cứu nạn, cứu hộ', fn: soTheoDoi },
    { id: 'tk', file: '10_Phieu_thong_ke_phuong_tien.docx', ten: 'Phiếu thống kê phương tiện phòng cháy, chữa cháy và cứu nạn, cứu hộ', fn: thongKe },
    { id: 'pc06', file: '11_PC06_Phuong_an_chua_chay_CNCH.docx', ten: 'Phương án chữa cháy, cứu nạn, cứu hộ của cơ sở (Mẫu PC06)', fn: pc06 },
    { id: 'kn', file: '12_Kien_nghi_Cong_an_xa.docx', ten: 'Văn bản kiến nghị của Công an xã gửi cơ sở', fn: kienNghiDoc }
  ];

  function buildAll(S, R, V, ids) {
    var sel = LIST.filter(function (d) { return !ids || ids.indexOf(d.id) >= 0; });
    var inHoSo = sel.filter(function (d) { return d.id !== 'bia' && d.id !== 'kn'; });
    var folder = 'HoSo_PCCC_' + kyHieu(S) + '/';
    return sel.map(function (d) {
      var bytes = d.id === 'bia' ? bia(S, R, V, inHoSo) : d.fn(S, R, V);
      return { name: folder + d.file, data: bytes };
    });
  }

  return { LIST: LIST, buildAll: buildAll, kyHieu: kyHieu, stripVN: stripVN };
})();

