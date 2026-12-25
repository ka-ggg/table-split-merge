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

  // 文件名安全化：替换各系统的非法字符、去首尾空白/末尾句点、限制长度。
  function safeFileName(s, fallback) {
    var name = String(s == null ? '' : s).replace(/[\\/:*?"<>|\x00-\x1f]/g, '_').trim().replace(/[. ]+$/, '');
    if (!name) name = fallback || '未命名';
    return name.slice(0, 60);
  }

  // 给一组文件名去重（大小写不敏感，Windows 解压也不互相覆盖）：重名自动加 _2、_3…
  function dedupeFileNames(names) {
    var used = {};
    return names.map(function (raw) {
      var original = String(raw == null ? '' : raw);
      var candidate = original, n = 2;
      while (Object.prototype.hasOwnProperty.call(used, candidate.toLowerCase())) {
        var dot = original.lastIndexOf('.');
        var base = dot > 0 ? original.slice(0, dot) : original;
        var ext = dot > 0 ? original.slice(dot) : '';
        candidate = base + '_' + n + ext;
        n++;
      }
      used[candidate.toLowerCase()] = true;
      return candidate;
    });
  }

  // 拆分计划：返回 [{name 最终文件名, title 分组名, dataRows, rows}]。
  // 文件名先经 safeFileName，再自动去重，ZIP 内不会互相覆盖。
  function splitPlan(table, mode, options) {
    options = options || {};
    var parts = mode === 'col'
      ? splitByColumn(table, parseInt(options.colIndex, 10) || 0)
      : splitByRows(table, options.rowsPerFile);
    var fmt = options.format === 'csv' ? 'csv' : 'xlsx';
    var base = safeFileName(options.baseName || '表格');
    var names = dedupeFileNames(parts.map(function (p) {
      return safeFileName(base + '_' + p.name) + '.' + fmt;
    }));
    return parts.map(function (p, i) {
      return {
        name: names[i], title: p.name,
        dataRows: Math.max(0, p.rows.length - 1), rows: p.rows
      };
    });
  }

  /* ---------- 合并 ---------- */

  // 合并多个 {header, body, source}：按表头名对齐，列取并集（按首次出现顺序），
  // 缺失列填空。addSource=true 时在最前面加「来源文件」列。
  // options.dedupe=true 时整行相同只留第一条（比较对齐后的数据列，来源列不参与）。
  // 始终返回 report（输入/输出行数、删除重复数、每表缺列/独有列）。
  function mergeTables(tables, addSource, options) {
    options = options || {};
    tables = tables || [];
    var dedupe = !!options.dedupe;
    var columns = [];
    tables.forEach(function (t) {
      (t.header || []).forEach(function (h) { if (columns.indexOf(h) === -1) columns.push(h); });
    });
    var header = addSource ? ['来源文件'].concat(columns) : columns.slice();
    var tableReports = tables.map(function (t, ti) {
      var own = t.header || [];
      var missing = columns.filter(function (c) { return own.indexOf(c) === -1; });
      var extra = own.filter(function (c) {
        return !tables.some(function (other, oi) {
          return oi !== ti && (other.header || []).indexOf(c) !== -1;
        });
      });
      return {
        source: t.source || '', rows: (t.body || []).length, columns: own.slice(),
        missingColumns: missing, extraColumns: extra
      };
    });
    var body = [];
    var seen = dedupe ? new Set() : null;
    var totalInputRows = 0, duplicatesRemoved = 0;
    tables.forEach(function (t) {
      var ownIndex = {};
      (t.header || []).forEach(function (h, i) { if (ownIndex[h] === undefined) ownIndex[h] = i; });
      var idx = columns.map(function (c) { return ownIndex[c] === undefined ? -1 : ownIndex[c]; });
      (t.body || []).forEach(function (r) {
        totalInputRows++;
        var out = idx.map(function (i) { return i === -1 || r[i] == null ? '' : r[i]; });
        if (dedupe) {
          var key = JSON.stringify(out);
          if (seen.has(key)) { duplicatesRemoved++; return; }
          seen.add(key);
        }
        body.push(addSource ? [t.source || ''].concat(out) : out);
      });
    });
    var report = {
      tableCount: tables.length,
      totalInputRows: totalInputRows,
      outputRows: body.length,
      duplicatesRemoved: duplicatesRemoved,
      dedupe: dedupe,
      addSource: !!addSource,
      columns: columns.slice(),
      outputColumns: header.slice(),
      tables: tableReports
    };
    return { header: header, body: body, report: report };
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

  /* ---------- 日期：Excel 序列号 / 歧义文本 ---------- */

  // ECMA-376 内置日期/时间格式 id（14–22、27–36、45–47、50–58）。
  var BUILTIN_DATE_IDS = {};
  [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58].forEach(function (id) { BUILTIN_DATE_IDS[id] = true; });
  // 仅时间的内置 id（18–21 时:分、32–35/55–56 上午下午时分、45–47 分秒）。
  var BUILTIN_TIME_ONLY_IDS = {};
  [18, 19, 20, 21, 32, 33, 34, 35, 45, 46, 47, 55, 56].forEach(function (id) { BUILTIN_TIME_ONLY_IDS[id] = true; });
  // 同时含日期与时间的内置 id（22 = m/d/yy h:mm）。
  var BUILTIN_DATE_TIME_IDS = { 22: true };

  function isDateFormatId(id) { return !!BUILTIN_DATE_IDS[id]; }

  // 去掉引号字面量、转义、[颜色]/[地区]/[条件] 方括号段、_x / *x 占位后，是否还有 y/m/d/h/s 日期时间标记。
  function cleanFormatCode(code) {
    return String(code == null ? '' : code)
      .replace(/"[^"]*"/g, '')
      .replace(/\\./g, '')
      .replace(/\[[^\]]*\]/g, '')
      .replace(/[_*]./g, '');
  }
  function isDateFormatCode(code) { return /[ymdhs]/i.test(cleanFormatCode(code)); }

  function builtinFormatInfo(id) {
    if (!BUILTIN_DATE_IDS[id]) return null;
    if (BUILTIN_DATE_TIME_IDS[id]) return { hasDate: true, hasTime: true, timeOnly: false };
    if (BUILTIN_TIME_ONLY_IDS[id]) return { hasDate: false, hasTime: true, timeOnly: true };
    return { hasDate: true, hasTime: false, timeOnly: false };
  }
  function customFormatInfo(code) {
    if (!isDateFormatCode(code)) return null;
    var clean = cleanFormatCode(code);
    var hasDate = /[yd]/i.test(clean);
    var hasTime = /[hs]/i.test(clean) || /am\/pm/i.test(clean);
    if (!hasDate && !hasTime) hasDate = /m/i.test(clean); // 只有 m（如 mmm）按月份日期处理
    if (hasDate && hasTime) return { hasDate: true, hasTime: true, timeOnly: false };
    if (hasTime) return { hasDate: false, hasTime: true, timeOnly: true };
    return { hasDate: true, hasTime: false, timeOnly: false };
  }
  function dateFormatInfo(formatId, code) {
    if (code != null && code !== '') {
      var custom = customFormatInfo(code);
      if (custom) return custom;
      return null; // 自定义代码覆盖了内置 id，但不是日期
    }
    return builtinFormatInfo(formatId);
  }

  function pad2(n) { return n < 10 ? '0' + n : String(n); }

  // Excel 序列号 -> {date:'YYYY-MM-DD', seconds: 当天秒数}。
  // 1900 系统：1=1900-01-01，59=1900-02-28，60 是 Excel 虚构的 1900-02-29，61=1900-03-01；
  // 1904 系统：0=1904-01-01。秒按四舍五入消除浮点误差。
  function excelSerialParts(serial, date1904) {
    var s = Number(serial);
    if (!isFinite(s)) return null;
    var days = Math.floor(s);
    var totalSeconds = Math.round((s - days) * 86400);
    if (totalSeconds >= 86400) { days += 1; totalSeconds -= 86400; }
    var date;
    if (date1904) {
      date = new Date(Date.UTC(1904, 0, 1) + days * 86400000);
    } else if (days === 60) {
      return { date: '1900-02-29', seconds: totalSeconds };
    } else {
      date = new Date(Date.UTC(1899, 11, 31) + (days > 60 ? days - 1 : days) * 86400000);
    }
    var dateStr = date.getUTCFullYear() + '-' + pad2(date.getUTCMonth() + 1) + '-' + pad2(date.getUTCDate());
    return { date: dateStr, seconds: totalSeconds };
  }

  function timeString(totalSeconds) {
    var h = Math.floor(totalSeconds / 3600), m = Math.floor((totalSeconds % 3600) / 60), s = totalSeconds % 60;
    return pad2(h) + ':' + pad2(m) + (s ? ':' + pad2(s) : '');
  }

  // fmt = {hasDate, hasTime, timeOnly}；日期格式按单元格数字格式决定输出日期还是日期+时间。
  function formatExcelSerial(serial, fmt, date1904) {
    var parts = excelSerialParts(serial, date1904);
    if (!parts) return '';
    fmt = fmt || { hasDate: true, hasTime: false };
    if (fmt.timeOnly || (!fmt.hasDate && fmt.hasTime)) return timeString(parts.seconds);
    if (!fmt.hasDate) return timeString(parts.seconds);
    var out = parts.date;
    if (fmt.hasTime) out += ' ' + timeString(parts.seconds);
    return out;
  }

  // 按月/日可互换的文本日期（如 03/04/2026）判为歧义：不改原值，只提示。
  // 年在前（2026/1/5、2026-03-04）与一侧 >12 的日期不算歧义。
  var AMBIG_DATE_RE = /^\s*(\d{1,2})([\/\-.])(\d{1,2})\2(\d{2}|\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?\s*$/;
  function isAmbiguousDateText(value) {
    if (typeof value !== 'string') return false;
    var m = AMBIG_DATE_RE.exec(value);
    if (!m) return false;
    var a = parseInt(m[1], 10), b = parseInt(m[3], 10);
    if (a < 1 || b < 1 || a > 12 || b > 12 || a === b) return false;
    if (m[5] !== undefined) {
      var hh = parseInt(m[5], 10);
      if (hh > 23 || parseInt(m[6], 10) > 59 || (m[7] !== undefined && parseInt(m[7], 10) > 59)) return false;
    }
    return true;
  }

  // table={header, body} -> [{row 数据行号(1起), col, column, value}]
  function detectAmbiguousDates(table) {
    var out = [];
    if (!table || !table.body) return out;
    var header = table.header || [];
    table.body.forEach(function (r, ri) {
      (r || []).forEach(function (v, ci) {
        if (isAmbiguousDateText(v)) {
          out.push({ row: ri + 1, col: ci, column: header[ci] || ('列' + (ci + 1)), value: v });
        }
      });
    });
    return out;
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

  // 解析 xl/styles.xml：自定义 numFmt 与 cellXfs 的 numFmtId。失败时返回空结构（不影响读表）。
  function parseXlsxStyles(xml) {
    var numFmts = {}, cellXfs = [];
    if (!xml) return { numFmts: numFmts, cellXfs: cellXfs };
    var numRe = /<numFmt\b[^>]*>/g, m;
    while ((m = numRe.exec(xml))) {
      var id = parseInt(attr(m[0], 'numFmtId'), 10);
      if (!isNaN(id)) numFmts[id] = attr(m[0], 'formatCode');
    }
    var block = /<cellXfs\b[^>]*>([\s\S]*?)<\/cellXfs>/.exec(xml);
    if (block) {
      var xfRe = /<xf\b[^>]*>/g, xm;
      while ((xm = xfRe.exec(block[1]))) {
        cellXfs.push({ numFmtId: parseInt(attr(xm[0], 'numFmtId'), 10) || 0 });
      }
    }
    return { numFmts: numFmts, cellXfs: cellXfs };
  }

  function isDate1904Workbook(wbXml) {
    var m = /<workbookPr\b[^>]*>/.exec(wbXml);
    if (!m) return false;
    var v = attr(m[0], 'date1904');
    return v === '1' || v === 'true' || v === 'TRUE';
  }

  function cellDateFormat(styles, styleIndex) {
    if (!styles || !styles.cellXfs || !styles.cellXfs.length) return null;
    var xf = styles.cellXfs[styleIndex || 0];
    if (!xf) return null;
    var code = Object.prototype.hasOwnProperty.call(styles.numFmts, xf.numFmtId) ? styles.numFmts[xf.numFmtId] : null;
    return dateFormatInfo(xf.numFmtId, code);
  }

  // XLSX Uint8Array -> [{name, rows}]（全部工作表）
  async function xlsxRead(bytes) {
    var files = await unzip(bytes);
    var dec = new TextDecoder('utf-8');
    function text(path) {
      var f = files.get(path);
      return f ? dec.decode(f) : '';
    }
    var styles = parseXlsxStyles(text('xl/styles.xml'));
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
    var date1904 = isDate1904Workbook(wbXml);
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
            else {
              value = raw;
              // 数值单元格（t=n 或省略）且单元格样式是日期格式 -> 转 ISO 字符串。
              // 仅此一种“显示修复”，不改普通数值；文本日期一律保持原值。
              if (raw !== '' && (type === '' || type === 'n')) {
                var sIdx = parseInt(attr(attrs, 's') || '0', 10) || 0;
                var fmt = cellDateFormat(styles, sIdx);
                if (fmt) {
                  var converted = formatExcelSerial(raw, fmt, date1904);
                  if (converted !== '') value = converted;
                }
              }
            }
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
    splitByRows: splitByRows, splitByColumn: splitByColumn, splitPlan: splitPlan,
    safeFileName: safeFileName, dedupeFileNames: dedupeFileNames, mergeTables: mergeTables,
    isDateFormatId: isDateFormatId, isDateFormatCode: isDateFormatCode,
    formatExcelSerial: formatExcelSerial, isAmbiguousDateText: isAmbiguousDateText,
    detectAmbiguousDates: detectAmbiguousDates,
    zipStore: zipStore, unzip: unzip, xlsxWrite: xlsxWrite, xlsxRead: xlsxRead, crc32: crc32
  };
  if (typeof module !== 'undefined' && module.exports) module.exports = api;
  global.TableCore = api;
})(typeof window !== 'undefined' ? window : globalThis);
