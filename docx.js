/* CrimTable: формування .docx (ZIP + OOXML) без сторонніх бібліотек.
   Той самий алгоритм, що й у мобільній версії. */
(function (root) {
  'use strict';

  var NS_W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  var NS_R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var NS_WP = 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing';
  var NS_A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  var NS_PIC = 'http://schemas.openxmlformats.org/drawingml/2006/picture';
  var REL = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  var DECL = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';

  var CM = 360000;            // EMU в 1 см
  var TEXT_W_CM = 16.5;       // ширина тексту на A4
  var PAGE_BODY_CM = 24.3;    // робоча висота сторінки з урахуванням підписів унизу
  var LINE_CM = 0.49;         // висота рядка 12 пт
  var SPARE_CM = 0.6;         // запас
  var CHARS_PER_LINE = 72;

  var encoder = new TextEncoder();

  /* ---------- текст ---------- */
  function clean(s) {
    return String(s == null ? '' : s)
      .replace(/[\x00-\x08\x0B\x0C\x0E-\x1F]/g, '')
      .replace(/[\r\n]/g, ' ')
      .replace(/\s{2,}/g, ' ')
      .trim();
  }
  function esc(s) {
    return s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  }
  function endWithPeriod(s) {
    return /[.!?…]$/.test(s) ? s : s + '.';
  }
  function capWord(w) {
    return w.split('-').map(function (p) {
      return p ? p.charAt(0).toUpperCase() + p.slice(1).toLowerCase() : p;
    }).join('-');
  }
  /* «олександр богаченко» -> «Олександр БОГАЧЕНКО» */
  function formatPerson(input) {
    var words = String(input == null ? '' : input).trim().split(/\s+/).filter(Boolean);
    if (!words.length) return '';
    return words.map(function (w, i) {
      return i === words.length - 1 ? w.toUpperCase() : capWord(w);
    }).join(' ');
  }
  /* Перша літера — мала (крім абревіатур на кшталт «ДТП»): текст іде після слів «за фактом». */
  function lowerFirst(s) {
    s = String(s == null ? '' : s);
    if (!s) return s;
    var first = s.charAt(0), lower = first.toLowerCase();
    if (first === lower) return s;
    if (s.length > 1) {
      var second = s.charAt(1);
      if (second !== second.toLowerCase()) return s;
    }
    return lower + s.slice(1);
  }
  /* ЄО/ЄРДР: 17 і більше символів -> «ЄРДР 12026…», менше -> «ЄО 1346».
     Уже введений префікс «ЄО»/«ЄРДР»/«№» ігнорується. */
  function formatEo(input) {
    var v = String(input == null ? '' : input).trim();
    var up = v.toUpperCase();
    if (up.indexOf('ЄРДР') === 0) v = v.slice(4);
    else if (up.indexOf('ЄО') === 0) v = v.slice(2);
    v = v.replace(/№/g, '').replace(/\s+/g, '');
    if (!v) return '';
    return (v.length >= 17 ? 'ЄРДР ' : 'ЄО ') + v;
  }
  /* '2026-10-12' -> '12.10.2026' */
  function formatDate(iso) {
    var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(iso || '');
    return m ? m[3] + '.' + m[2] + '.' + m[1] : String(iso || '');
  }
  function countLines(text) {
    var n = Array.from(text).length;
    return n === 0 ? 1 : Math.ceil(n / CHARS_PER_LINE);
  }

  /* ---------- OOXML ---------- */
  function run(text, bold, size) {
    size = size || 24;
    var b = bold ? '<w:b/>' : '';
    return '<w:r><w:rPr>' + b + '<w:sz w:val="' + size + '"/><w:szCs w:val="' + size + '"/></w:rPr>' +
      '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
  }
  function para(runs, align, keepNext) {
    return '<w:p><w:pPr>' + (keepNext ? '<w:keepNext/>' : '') +
      '<w:spacing w:after="0"/><w:jc w:val="' + (align || 'both') + '"/></w:pPr>' + runs + '</w:p>';
  }
  function emptyPara() { return '<w:p><w:pPr><w:spacing w:after="0"/></w:pPr></w:p>'; }

  function imagePara(index, rId, ext, cx, cy, pageBreak) {
    var id = index + 1;
    return '<w:p><w:pPr><w:keepNext/>' + (pageBreak ? '<w:pageBreakBefore/>' : '') +
      '<w:spacing w:after="0"/><w:jc w:val="center"/></w:pPr>' +
      '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">' +
      '<wp:extent cx="' + cx + '" cy="' + cy + '"/>' +
      '<wp:docPr id="' + id + '" name="Рисунок ' + id + '"/>' +
      '<wp:cNvGraphicFramePr><a:graphicFrameLocks noChangeAspect="1"/></wp:cNvGraphicFramePr>' +
      '<a:graphic><a:graphicData uri="' + NS_PIC + '"><pic:pic>' +
      '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="image' + id + '.' + ext + '"/><pic:cNvPicPr/></pic:nvPicPr>' +
      '<pic:blipFill><a:blip r:embed="' + rId + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>' +
      '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>' +
      '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>' +
      '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r></w:p>';
  }

  function headerXml(text) {
    return DECL + '<w:hdr xmlns:w="' + NS_W + '" xmlns:r="' + NS_R + '">' +
      '<w:p><w:pPr><w:spacing w:after="0"/><w:jc w:val="right"/></w:pPr>' + run(text) + '</w:p></w:hdr>';
  }
  function signLine(label, name) {
    return '<w:p><w:pPr><w:tabs><w:tab w:val="right" w:pos="9355"/></w:tabs><w:spacing w:after="0"/></w:pPr>' +
      run(label) + '<w:r><w:tab/></w:r>' + run(name) + '</w:p>';
  }
  function footerXml(criminalist, investigator, role) {
    return DECL + '<w:ftr xmlns:w="' + NS_W + '" xmlns:r="' + NS_R + '">' +
      signLine('Спеціаліст:', criminalist) + emptyPara() + signLine(role + ':', investigator) + '</w:ftr>';
  }

  var STYLES = DECL + '<w:styles xmlns:w="' + NS_W + '"><w:docDefaults><w:rPrDefault><w:rPr>' +
    '<w:rFonts w:ascii="Times New Roman" w:hAnsi="Times New Roman" w:eastAsia="Times New Roman" w:cs="Times New Roman"/>' +
    '<w:sz w:val="24"/><w:szCs w:val="24"/><w:lang w:val="uk-UA" w:eastAsia="en-US" w:bidi="ar-SA"/></w:rPr></w:rPrDefault>' +
    '<w:pPrDefault><w:pPr><w:spacing w:after="0" w:line="240" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>' +
    '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style></w:styles>';

  var CT = DECL + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Default Extension="jpeg" ContentType="image/jpeg"/>' +
    '<Default Extension="png" ContentType="image/png"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>' +
    '<Override PartName="/word/header1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
    '<Override PartName="/word/header2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.header+xml"/>' +
    '<Override PartName="/word/footer1.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/>' +
    '<Override PartName="/word/footer2.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.footer+xml"/></Types>';

  var ROOT_RELS = DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="' + REL + '/officeDocument" Target="word/document.xml"/></Relationships>';

  var SECT = '<w:sectPr><w:headerReference w:type="default" r:id="rId2"/><w:headerReference w:type="first" r:id="rId3"/>' +
    '<w:footerReference w:type="default" r:id="rId4"/><w:footerReference w:type="first" r:id="rId5"/>' +
    '<w:pgSz w:w="11906" w:h="16838"/>' +
    '<w:pgMar w:top="1134" w:right="850" w:bottom="1134" w:left="1701" w:header="708" w:footer="708" w:gutter="0"/>' +
    '<w:titlePg/></w:sectPr>';

  /* ---------- ZIP (без стиснення) ---------- */
  var CRC_TABLE = (function () {
    var t = new Uint32Array(256);
    for (var n = 0; n < 256; n++) {
      var c = n;
      for (var k = 0; k < 8; k++) c = (c & 1) ? (0xEDB88320 ^ (c >>> 1)) : (c >>> 1);
      t[n] = c >>> 0;
    }
    return t;
  })();
  function crc32(data) {
    var c = 0xFFFFFFFF;
    for (var i = 0; i < data.length; i++) c = CRC_TABLE[(c ^ data[i]) & 0xFF] ^ (c >>> 8);
    return (c ^ 0xFFFFFFFF) >>> 0;
  }
  function buildZip(entries) {
    var chunks = [], central = [], offset = 0, centralSize = 0;
    entries.forEach(function (e) {
      var name = encoder.encode(e.name);
      var crc = crc32(e.data), size = e.data.length;

      var lh = new DataView(new ArrayBuffer(30));
      lh.setUint32(0, 0x04034b50, true); lh.setUint16(4, 20, true); lh.setUint16(6, 0x0800, true);
      lh.setUint16(8, 0, true); lh.setUint16(10, 0, true); lh.setUint16(12, 0x0021, true);
      lh.setUint32(14, crc, true); lh.setUint32(18, size, true); lh.setUint32(22, size, true);
      lh.setUint16(26, name.length, true); lh.setUint16(28, 0, true);
      chunks.push(new Uint8Array(lh.buffer), name, e.data);

      var cd = new DataView(new ArrayBuffer(46));
      cd.setUint32(0, 0x02014b50, true); cd.setUint16(4, 20, true); cd.setUint16(6, 20, true);
      cd.setUint16(8, 0x0800, true); cd.setUint16(10, 0, true); cd.setUint16(12, 0, true);
      cd.setUint16(14, 0x0021, true); cd.setUint32(16, crc, true); cd.setUint32(20, size, true);
      cd.setUint32(24, size, true); cd.setUint16(28, name.length, true); cd.setUint16(30, 0, true);
      cd.setUint16(32, 0, true); cd.setUint16(34, 0, true); cd.setUint16(36, 0, true);
      cd.setUint32(38, 0, true); cd.setUint32(42, offset, true);
      central.push(new Uint8Array(cd.buffer), name);
      centralSize += 46 + name.length;

      offset += 30 + name.length + size;
    });
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true); end.setUint16(4, 0, true); end.setUint16(6, 0, true);
    end.setUint16(8, entries.length, true); end.setUint16(10, entries.length, true);
    end.setUint32(12, centralSize, true); end.setUint32(16, offset, true); end.setUint16(20, 0, true);

    var all = chunks.concat(central, [new Uint8Array(end.buffer)]);
    var total = 0; all.forEach(function (c) { total += c.length; });
    var out = new Uint8Array(total), pos = 0;
    all.forEach(function (c) { out.set(c, pos); pos += c.length; });
    return out;
  }

  /* ---------- збирання документа ----------
     info:   { criminalist, investigator, role: 'Слідчий'|'Дізнавач', date: 'РРРР-ММ-ДД', eo, what }
     images: [{ bytes: Uint8Array, ext: 'jpeg'|'png', w, h, caption, kind }] */
  function buildDocx(info, images) {
    var dateStr = formatDate(info.date);
    var criminalist = formatPerson(clean(info.criminalist));
    var investigator = formatPerson(clean(info.investigator));
    var role = info.role === 'Дізнавач' ? 'Дізнавач' : 'Слідчий';

    var intro = 'до протоколу огляду місця події від ' + dateStr + ' року';
    var what = lowerFirst(clean(info.what));
    while (what.slice(-1) === '.') what = what.slice(0, -1).trim();
    if (what) intro += ' за фактом ' + what;
    var eo = formatEo(clean(info.eo));
    if (eo) intro += ' (' + eo + ')';
    intro = endWithPeriod(intro);

    var body = [];
    body.push(para(run('ІЛЮСТРАТИВНА ТАБЛИЦЯ', true, 32), 'center'));
    body.push(para(run(intro), 'center'));
    body.push(emptyPara());

    var n = images.length, caps = [], nat = [];
    images.forEach(function (im, i) {
      var kind = clean(im.kind);
      var c = clean(im.caption);
      var text = c;
      if (kind) text = c ? kind + ' ' + lowerFirst(c) : kind;
      var cap = 'Ілюстрація ' + (i + 1) + '.';
      if (text) cap = endWithPeriod(cap + ' ' + text);
      caps.push(cap);
      var w = im.w, h = im.h;
      if (!(w > 0) || !(h > 0)) { w = 4; h = 3; }
      nat.push(TEXT_W_CM * h / w);
    });

    // висоти фото по парах (1+2, 3+4, …)
    var hc = new Array(n).fill(0);
    for (var s = 0; s < n; s += 2) {
      var has2 = s + 1 < n;
      var overhead = countLines(caps[s]) * LINE_CM;
      if (s === 0) overhead += 0.65 + countLines(intro) * LINE_CM + LINE_CM;
      if (has2) overhead += countLines(caps[s + 1]) * LINE_CM + LINE_CM;
      var avail = PAGE_BODY_CM - overhead - SPARE_CM;
      var half = avail / 2;
      if (!has2) { hc[s] = Math.max(3, Math.min(nat[s], half)); continue; }
      var a = nat[s], b = nat[s + 1], ha, hb;
      if (a <= half) { ha = a; hb = Math.min(b, avail - a); }
      else if (b <= half) { hb = b; ha = Math.min(a, avail - b); }
      else { ha = half; hb = half; }
      hc[s] = Math.max(3, ha);
      hc[s + 1] = Math.max(3, hb);
    }

    var rels = [], media = [];
    var textW = Math.round(TEXT_W_CM * CM);
    images.forEach(function (im, i) {
      var rId = 'rId' + (10 + i);
      var fileName = 'image' + (i + 1) + '.' + im.ext;
      var w = im.w, h = im.h;
      if (!(w > 0) || !(h > 0)) { w = 4; h = 3; }
      var cy = Math.round(hc[i] * CM);
      var cx = Math.round(cy * w / h);
      if (cx > textW) { cx = textW; cy = Math.round(cx * h / w); }

      body.push(imagePara(i, rId, im.ext, cx, cy, i > 0 && i % 2 === 0));
      body.push(para(run(caps[i]), 'center'));
      if (i % 2 === 0 && i !== n - 1) body.push(emptyPara());

      rels.push('<Relationship Id="' + rId + '" Type="' + REL + '/image" Target="media/' + fileName + '"/>');
      media.push({ name: 'word/media/' + fileName, data: im.bytes });
    });

    var documentXml = DECL + '<w:document xmlns:w="' + NS_W + '" xmlns:r="' + NS_R + '" xmlns:wp="' + NS_WP +
      '" xmlns:a="' + NS_A + '" xmlns:pic="' + NS_PIC + '"><w:body>' + body.join('') + SECT + '</w:body></w:document>';

    var docRels = DECL + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
      '<Relationship Id="rId1" Type="' + REL + '/styles" Target="styles.xml"/>' +
      '<Relationship Id="rId2" Type="' + REL + '/header" Target="header1.xml"/>' +
      '<Relationship Id="rId3" Type="' + REL + '/header" Target="header2.xml"/>' +
      '<Relationship Id="rId4" Type="' + REL + '/footer" Target="footer1.xml"/>' +
      '<Relationship Id="rId5" Type="' + REL + '/footer" Target="footer2.xml"/>' +
      rels.join('') + '</Relationships>';

    var B = function (str) { return encoder.encode(str); };
    var entries = [
      { name: '[Content_Types].xml', data: B(CT) },
      { name: '_rels/.rels', data: B(ROOT_RELS) },
      { name: 'word/document.xml', data: B(documentXml) },
      { name: 'word/_rels/document.xml.rels', data: B(docRels) },
      { name: 'word/styles.xml', data: B(STYLES) },
      { name: 'word/header1.xml', data: B(headerXml('Продовження додатка 1')) },
      { name: 'word/header2.xml', data: B(headerXml('Додаток 1')) },
      { name: 'word/footer1.xml', data: B(footerXml(criminalist, investigator, role)) },
      { name: 'word/footer2.xml', data: B(footerXml(criminalist, investigator, role)) }
    ].concat(media);
    return buildZip(entries);
  }

  var api = { buildDocx: buildDocx, formatPerson: formatPerson, formatDate: formatDate, lowerFirst: lowerFirst, formatEo: formatEo };
  root.CrimDocx = api;
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
})(typeof window !== 'undefined' ? window : globalThis);
