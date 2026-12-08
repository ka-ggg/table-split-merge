/* 表格拆分/合并工具 · 核心逻辑（纯前端，零依赖）
 * CSV 解析/生成、按行数/按列值拆分、多表合并、XLSX 读写、ZIP 打包。
 * 浏览器与 Node 共用：浏览器挂到 window.TableCore，Node 走 module.exports（供测试）。
 */
(function (global) {
  'use strict';

  /* ---------- CSV ---------- */

  // 解析 CSV/TSV 文本为二维数组（字符串）。处理引号、转义双引号、CRLF。
  function parseCSV(text, delimiter) {
    if (text.charCodeAt(0) === 0xfeff) text = text.slice(1);
    if (!delimiter) {
      var firstLine = text.split(/\r\n|\r|\n/, 1)[0] || '';
      delimiter = firstLine.indexOf('\t') > -1 && firstLine.indexOf(',') === -1 ? '\t' : ',';
    }
    var rows = [], row = [], field = '', inQuotes = false, i, c;
    for (i = 0; i < text.length; i++) {
      c = text[i];
      if (inQuotes) {
        if (c === '"') {
          if (text[i + 1] === '"') { field += '"'; i++; }
          else inQuotes = false;
        } else field += c;
      } else if (c === '"') {
        inQuotes = true;
      } else if (c === delimiter) {
        row.push(field); field = '';
      } else if (c === '\n' || c === '\r') {
        if (c === '\r' && text[i + 1] === '\n') i++;
        row.push(field); field = '';
        rows.push(row); row = [];
      } else field += c;
    }
    if (field !== '' || row.length) { row.push(field); rows.push(row); }
    // 去掉末尾全空行
    while (rows.length && rows[rows.length - 1].every(function (v) { return v === ''; })) rows.pop();
    return rows;
  }

  function csvEscape(v) {
    v = v == null ? '' : String(v);
    return /[",\r\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v;
  }

  // 生成 CSV 文本，带 BOM 以便 Excel 正确识别中文。
  function toCSV(rows) {
    return '﻿' + rows.map(function (r) { return r.map(csvEscape).join(','); }).join('\r\n') + '\r\n';
  }

  /* ---------- 表格规整 ---------- */

  // 把二维数组补齐为等宽，返回 {header, body}。hasHeader=false 时生成列名 列1、列2…
  function normalize(rows, hasHeader) {
    var width = rows.reduce(function (m, r) { return Math.max(m, r.length); }, 0);
    var padded = rows.map(function (r) {
      var out = r.slice();
      while (out.length < width) out.push('');
      return out.map(function (v) { return v == null ? '' : String(v); });
    });
    if (!padded.length) return { header: [], body: [] };
    if (hasHeader) {
      var header = padded[0].map(function (h, i) { return h.trim() === '' ? '列' + (i + 1) : h; });
      // 重名表头加后缀，避免合并时串列
      var seen = {};
      header = header.map(function (h) {
        if (seen[h]) { seen[h]++; return h + '_' + seen[h]; }
        seen[h] = 1; return h;
      });
      return { header: header, body: padded.slice(1) };
    }
    var gen = [];
    for (var i = 0; i < width; i++) gen.push('列' + (i + 1));
    return { header: gen, body: padded };
  }

  /* ---------- 拆分 ---------- */

  // 按行数拆：每份 rowsPerFile 行数据（不含表头），每份都带表头。
  function splitByRows(table, rowsPerFile) {
    var n = Math.max(1, Math.floor(rowsPerFile) || 1);
    var parts = [];
    for (var i = 0; i < table.body.length; i += n) {
      parts.push({ name: '第' + (parts.length + 1) + '份', rows: [table.header].concat(table.body.slice(i, i + n)) });
    }
    if (!parts.length) parts.push({ name: '第1份', rows: [table.header] });
    return parts;
  }

  // 按某列的值拆：相同值归到同一份，份名取该值（空值归「空值」）。
  function splitByColumn(table, colIndex) {
    var groups = new Map();
    table.body.forEach(function (r) {
      var key = (r[colIndex] == null ? '' : String(r[colIndex])).trim();
      if (!groups.has(key)) groups.set(key, []);
      groups.get(key).push(r);
    });
    var parts = [];
    groups.forEach(function (rows, key) {
      parts.push({ name: key === '' ? '空值' : key, rows: [table.header].concat(rows) });
    });
    if (!parts.length) parts.push({ name: '全部', rows: [table.header] });
    return parts;
  }

  /* ---------- 合并 ---------- */

  // 合并多个 {header, body, source}：按表头名对齐，列取并集（按首次出现顺序），
  // 缺失列填空。addSource=true 时在最前面加「来源文件」列。
  function mergeTables(tables, addSource) {
    var columns = [];
    tables.forEach(function (t) {
      t.header.forEach(function (h) { if (columns.indexOf(h) === -1) columns.push(h); });
    });
    var header = addSource ? ['来源文件'].concat(columns) : columns.slice();
    var body = [];
    tables.forEach(function (t) {
      var idx = columns.map(function (c) { return t.header.indexOf(c); });
      t.body.forEach(function (r) {
        var out = idx.map(function (i) { return i === -1 ? '' : r[i]; });
        body.push(addSource ? [t.source || ''].concat(out) : out);
      });
    });
    return { header: header, body: body };
  }

  /* ---------- ZIP（store 无压缩）+ CRC32 ---------- */

  var crcTable = null;
  function crc32(bytes) {
    if (!crcTable) {
      crcTable = [];
      for (var n = 0; n < 256; n++) {
        var c = n;
        for (var k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
        crcTable[n] = c >>> 0;
      }
    }
    var crc = 0xffffffff;
    for (var i = 0; i < bytes.length; i++) crc = crcTable[(crc ^ bytes[i]) & 0xff] ^ (crc >>> 8);
    return (crc ^ 0xffffffff) >>> 0;
  }

  // files: [{name, data:Uint8Array}] -> Uint8Array（ZIP）
  function zipStore(files) {
    var enc = new TextEncoder();
    var chunks = [], central = [], offset = 0;
    files.forEach(function (f) {
      var nameBytes = enc.encode(f.name);
      var crc = crc32(f.data);
      var local = new DataView(new ArrayBuffer(30));
      local.setUint32(0, 0x04034b50, true);
      local.setUint16(4, 20, true);            // version needed
      local.setUint16(6, 0x0800, true);        // UTF-8 文件名标志
      local.setUint16(8, 0, true);             // store
      local.setUint16(10, 0, true);            // time
      local.setUint16(12, 0x21, true);         // date 1980-01-01
      local.setUint32(14, crc, true);
      local.setUint32(18, f.data.length, true);
      local.setUint32(22, f.data.length, true);
      local.setUint16(26, nameBytes.length, true);
      local.setUint16(28, 0, true);
      chunks.push(new Uint8Array(local.buffer), nameBytes, f.data);

      var cen = new DataView(new ArrayBuffer(46));
      cen.setUint32(0, 0x02014b50, true);
      cen.setUint16(4, 20, true);
      cen.setUint16(6, 20, true);
      cen.setUint16(8, 0x0800, true);
      cen.setUint16(10, 0, true);
      cen.setUint16(12, 0, true);
      cen.setUint16(14, 0x21, true);
      cen.setUint32(16, crc, true);
      cen.setUint32(20, f.data.length, true);
      cen.setUint32(24, f.data.length, true);
      cen.setUint16(28, nameBytes.length, true);
      cen.setUint32(42, offset, true);
      central.push(new Uint8Array(cen.buffer), nameBytes);
      offset += 30 + nameBytes.length + f.data.length;
    });
    var centralSize = central.reduce(function (s, c) { return s + c.length; }, 0);
    var end = new DataView(new ArrayBuffer(22));
    end.setUint32(0, 0x06054b50, true);
    end.setUint16(8, files.length, true);
    end.setUint16(10, files.length, true);
    end.setUint32(12, centralSize, true);
    end.setUint32(16, offset, true);
    var all = chunks.concat(central, [new Uint8Array(end.buffer)]);
    var total = all.reduce(function (s, c) { return s + c.length; }, 0);
    var out = new Uint8Array(total), pos = 0;
    all.forEach(function (c) { out.set(c, pos); pos += c.length; });
    return out;
  }

  // 解 ZIP（store / deflate）。返回 Map<name, Uint8Array>
  async function unzip(bytes) {
    var view = new DataView(bytes.buffer, bytes.byteOffset, bytes.byteLength);
    // 找 EOCD
    var eocd = -1;
    for (var i = bytes.length - 22; i >= 0 && i >= bytes.length - 22 - 65536; i--) {
      if (view.getUint32(i, true) === 0x06054b50) { eocd = i; break; }
    }
    if (eocd === -1) throw new Error('不是有效的 ZIP/XLSX 文件');
    var count = view.getUint16(eocd + 10, true);
    var pos = view.getUint32(eocd + 16, true);
    var dec = new TextDecoder('utf-8');
    var result = new Map();
    for (var n = 0; n < count; n++) {
      if (view.getUint32(pos, true) !== 0x02014b50) break;
      var method = view.getUint16(pos + 10, true);
      var compSize = view.getUint32(pos + 20, true);
      var nameLen = view.getUint16(pos + 28, true);
      var extraLen = view.getUint16(pos + 30, true);
      var commentLen = view.getUint16(pos + 32, true);
      var localOffset = view.getUint32(pos + 42, true);
      var name = dec.decode(bytes.subarray(pos + 46, pos + 46 + nameLen));
      var lNameLen = view.getUint16(localOffset + 26, true);
      var lExtraLen = view.getUint16(localOffset + 28, true);
      var dataStart = localOffset + 30 + lNameLen + lExtraLen;
      var comp = bytes.subarray(dataStart, dataStart + compSize);
      var data;
      if (method === 0) data = comp.slice();
      else if (method === 8) {
        var stream = new Blob([comp]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
        data = new Uint8Array(await new Response(stream).arrayBuffer());
      } else throw new Error('不支持的压缩方式: ' + method);
      result.set(name, data);
      pos += 46 + nameLen + extraLen + commentLen;
    }
    return result;
  }

  /* ---------- XLSX ---------- */

  function xmlEscape(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;')
      .replace(/[\x00-\x08\x0b\x0c\x0e-\x1f]/g, '');
  }
  function xmlUnescape(s) {
    return s.replace(/&#x([0-9a-fA-F]+);/g, function (_, h) { return String.fromCodePoint(parseInt(h, 16)); })
      .replace(/&#(\d+);/g, function (_, d) { return String.fromCodePoint(parseInt(d, 10)); })
      .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
      .replace(/&apos;/g, "'").replace(/&amp;/g, '&');
  }
  function colName(i) {
    var s = '';
    i++;
    while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); }
    return s;
  }
  function colIndex(ref) {
    var m = /^([A-Z]+)/.exec(ref || '');
    if (!m) return 0;
    var n = 0;
    for (var i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64);
    return n - 1;
  }
  // 无前导零的纯数字写成数值单元格（可求和），其余写文本（保住 001 这类编号）。
  var NUM_RE = /^-?(0|[1-9]\d*)(\.\d+)?([eE][+-]?\d+)?$/;

  // rows 二维数组 -> XLSX Uint8Array（单表）
  function xlsxWrite(rows, sheetName) {
    var enc = new TextEncoder();
    sheetName = (sheetName || 'Sheet1').replace(/[\\/?*\[\]:]/g, '_').slice(0, 31) || 'Sheet1';
    var sheetRows = rows.map(function (r, ri) {
      var cells = r.map(function (v, ci) {
        v = v == null ? '' : String(v);
        if (v === '') return '';
        var ref = colName(ci) + (ri + 1);
        if (NUM_RE.test(v.trim()) && v.trim() === v) return '<c r="' + ref + '"><v>' + v + '</v></c>';
        return '<c r="' + ref + '" t="inlineStr"><is><t xml:space="preserve">' + xmlEscape(v) + '</t></is></c>';
      }).join('');
      return '<row r="' + (ri + 1) + '">' + cells + '</row>';
    }).join('');
    var files = [
      { name: '[Content_Types].xml', data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/><Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/></Types>') },
      { name: '_rels/.rels', data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/></Relationships>') },
      { name: 'xl/workbook.xml', data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><sheets><sheet name="' + xmlEscape(sheetName) + '" sheetId="1" r:id="rId1"/></sheets></workbook>') },
      { name: 'xl/_rels/workbook.xml.rels', data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/></Relationships>') },
      { name: 'xl/worksheets/sheet1.xml', data: enc.encode('<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData>' + sheetRows + '</sheetData></worksheet>') }
    ];
    return zipStore(files);
  }

  function attr(tag, name) {
    var m = new RegExp(name + '="([^"]*)"').exec(tag);
    return m ? xmlUnescape(m[1]) : '';
  }

  // XLSX Uint8Array -> [{name, rows}]（全部工作表）
  async function xlsxRead(bytes) {
    var files = await unzip(bytes);
    var dec = new TextDecoder('utf-8');
    function text(path) {
      var f = files.get(path);
      return f ? dec.decode(f) : '';
    }
    // 共享字符串
    var shared = [];
    var ssXml = text('xl/sharedStrings.xml');
    if (ssXml) {
      var siRe = /<si>([\s\S]*?)<\/si>/g, m;
      while ((m = siRe.exec(ssXml))) {
        var parts = [], tRe = /<t[^>]*>([\s\S]*?)<\/t>/g, tm;
        while ((tm = tRe.exec(m[1]))) parts.push(xmlUnescape(tm[1]));
        shared.push(parts.join(''));
      }
    }
    // 工作簿 -> 表名与路径
    var rels = {};
    var relXml = text('xl/_rels/workbook.xml.rels');
    var relRe = /<Relationship\b[^>]*>/g, rm;
    while ((rm = relRe.exec(relXml))) rels[attr(rm[0], 'Id')] = attr(rm[0], 'Target');
    var wbXml = text('xl/workbook.xml');
    var sheets = [];
    var sheetRe = /<sheet\b[^>]*>/g, sm;
    while ((sm = sheetRe.exec(wbXml))) {
      var name = attr(sm[0], 'name') || 'Sheet';
      var rid = attr(sm[0], 'r:id');
      var target = rels[rid] || '';
      var path = target.charAt(0) === '/' ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      sheets.push({ name: name, path: path });
    }
    if (!sheets.length) sheets = [{ name: 'Sheet1', path: 'xl/worksheets/sheet1.xml' }];

    return sheets.map(function (sh) {
      var xml = text(sh.path);
      var rows = [];
      var rowRe = /<row\b[^>]*>([\s\S]*?)<\/row>|<row\b[^>]*\/>/g, rowM;
      while ((rowM = rowRe.exec(xml))) {
        var inner = rowM[1] || '';
        var cells = [];
        var cellRe = /<c\b([^>]*)>([\s\S]*?)<\/c>|<c\b([^>]*)\/>/g, cm;
        while ((cm = cellRe.exec(inner))) {
          var attrs = cm[1] || cm[3] || '';
          var body = cm[2] || '';
          var ci = colIndex(attr(attrs, 'r'));
          var type = attr(attrs, 't');
          var value = '';
          if (type === 'inlineStr') {
            var ps = [], tr = /<t[^>]*>([\s\S]*?)<\/t>/g, tmm;
            while ((tmm = tr.exec(body))) ps.push(xmlUnescape(tmm[1]));
            value = ps.join('');
          } else {
            var vm = /<v>([\s\S]*?)<\/v>/.exec(body);
            var raw = vm ? xmlUnescape(vm[1]) : '';
            if (type === 's') value = shared[parseInt(raw, 10)] || '';
            else if (type === 'b') value = raw === '1' ? 'TRUE' : 'FALSE';
            else value = raw;
          }
          while (cells.length <= ci) cells.push('');
          cells[ci] = value;
        }
        rows.push(cells);
      }
      while (rows.length && rows[rows.length - 1].every(function (v) { return v === ''; })) rows.pop();
      return { name: sh.name, rows: rows };
    });
  }

  var api = {
    parseCSV: parseCSV, toCSV: toCSV, normalize: normalize,
    splitByRows: splitByRows, splitByColumn: splitByColumn, mergeTables: mergeTables,
    zipStore: zipStore, unzip: unzip, xlsxWrite: xlsxWrite, xlsxRead: xlsxRead, crc32: crc32
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.TableCore = api;
})(typeof window !== 'undefined' ? window : globalThis);
