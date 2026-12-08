/* 核心逻辑自测：node tests/core.test.js */
const assert = require('assert');
const C = require('../core.js');

(async () => {
  // CSV 解析：引号、逗号、换行、CRLF、BOM
  const csv = '﻿姓名,班级,备注\r\n张三,一班,"含,逗号"\r\n李四,二班,"含""引号"""\n王五,一班,普通\n';
  const rows = C.parseCSV(csv);
  assert.deepStrictEqual(rows[0], ['姓名', '班级', '备注']);
  assert.deepStrictEqual(rows[1], ['张三', '一班', '含,逗号']);
  assert.deepStrictEqual(rows[2], ['李四', '二班', '含"引号"']);
  assert.strictEqual(rows.length, 4);

  // CSV 生成可往返
  assert.deepStrictEqual(C.parseCSV(C.toCSV(rows)), rows);
  assert.strictEqual(C.toCSV(rows).charCodeAt(0), 0xfeff, 'CSV 应带 BOM');

  // TSV 自动识别
  assert.deepStrictEqual(C.parseCSV('a\tb\n1\t2\n'), [['a', 'b'], ['1', '2']]);

  const table = C.normalize(rows, true);
  assert.deepStrictEqual(table.header, ['姓名', '班级', '备注']);
  assert.strictEqual(table.body.length, 3);

  // 按行数拆
  const byRows = C.splitByRows(table, 2);
  assert.strictEqual(byRows.length, 2);
  assert.strictEqual(byRows[0].rows.length, 3); // 表头+2
  assert.strictEqual(byRows[1].rows.length, 2); // 表头+1
  assert.deepStrictEqual(byRows[1].rows[0], table.header);

  // 按列值拆
  const byCol = C.splitByColumn(table, 1);
  assert.strictEqual(byCol.length, 2);
  const yiban = byCol.find(p => p.name === '一班');
  assert.strictEqual(yiban.rows.length, 3); // 表头+张三+王五

  // 合并：表头并集对齐 + 来源列
  const t2 = C.normalize(C.parseCSV('班级,姓名,分数\n一班,赵六,90\n'), true);
  const merged = C.mergeTables([
    { header: table.header, body: table.body, source: 'a.csv' },
    { header: t2.header, body: t2.body, source: 'b.csv' },
  ], true);
  assert.deepStrictEqual(merged.header, ['来源文件', '姓名', '班级', '备注', '分数']);
  assert.strictEqual(merged.body.length, 4);
  assert.deepStrictEqual(merged.body[3], ['b.csv', '赵六', '一班', '', '90']);
  assert.deepStrictEqual(merged.body[0], ['a.csv', '张三', '一班', '含,逗号', '']);

  // 重名/空表头规整
  const dup = C.normalize([['a', 'a', ''], ['1', '2', '3']], true);
  assert.deepStrictEqual(dup.header, ['a', 'a_2', '列3']);

  // XLSX 写入再读回（含中文、数字、带前导零编号、特殊字符）
  const xrows = [['姓名', '学号', '分数', '备注'], ['张三', '001', '95.5', 'a<b>&"c"'], ['李四', '002', '80', '']];
  const xbytes = C.xlsxWrite(xrows, '成绩表');
  assert.strictEqual(xbytes[0], 0x50); assert.strictEqual(xbytes[1], 0x4b); // PK
  const sheets = await C.xlsxRead(xbytes);
  assert.strictEqual(sheets.length, 1);
  assert.strictEqual(sheets[0].name, '成绩表');
  // 末尾空单元格在 XLSX 中省略，读回后由 normalize 补齐
  assert.deepStrictEqual(C.normalize(sheets[0].rows, false).body, xrows);

  // ZIP 打包再解包
  const zip = C.zipStore([
    { name: '一班.csv', data: new TextEncoder().encode(C.toCSV(byCol[0].rows)) },
    { name: '二班.csv', data: new TextEncoder().encode(C.toCSV(byCol[1].rows)) },
  ]);
  const unzipped = await C.unzip(zip);
  assert.strictEqual(unzipped.size, 2);
  assert.ok(unzipped.has('一班.csv'));
  assert.deepStrictEqual(
    C.parseCSV(new TextDecoder().decode(unzipped.get('一班.csv'))),
    byCol[0].rows
  );

  // 空表/只有表头不崩
  assert.strictEqual(C.splitByRows(C.normalize([['a']], true), 10).length, 1);
  assert.strictEqual(C.splitByColumn(C.normalize([['a']], true), 0).length, 1);

  console.log('ALL TESTS PASSED');
})().catch(e => { console.error(e); process.exit(1); });
