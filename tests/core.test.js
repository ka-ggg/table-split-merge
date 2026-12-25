/* 核心逻辑自测：node tests/core.test.js */
const assert = require('assert');
const fs = require('fs');
const path = require('path');
const C = require('../core.js');
const fx = name => fs.readFileSync(path.join(__dirname, 'fixtures', name));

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

  // ---------- 新增：Excel 日期格式识别（真实样式） ----------
  const dateIds = [14, 15, 16, 17, 18, 19, 20, 21, 22, 27, 28, 29, 30, 31, 32, 33, 34, 35, 36,
    45, 46, 47, 50, 51, 52, 53, 54, 55, 56, 57, 58];
  dateIds.forEach(id => assert.strictEqual(C.isDateFormatId(id), true, '内置日期格式 id ' + id));
  [0, 1, 2, 3, 4, 9, 10, 11, 12, 37, 44, 48, 49, 59].forEach(id =>
    assert.strictEqual(C.isDateFormatId(id), false, '非日期格式 id ' + id));
  ['yyyy-mm-dd', 'mm-dd-yy', 'd-mmm-yy', 'm/d/yy h:mm', 'yyyy"年"m"月"d"日"',
    '[$-409]d-mmm-yy', '[h]:mm:ss', 'h:mm AM/PM', 'mmmm', 'm/d/yyyy', 'yy', 'd'].forEach(code =>
    assert.strictEqual(C.isDateFormatCode(code), true, '日期格式代码 ' + code));
  ['General', '0', '0.00', '#,##0', '0.00%', '0.00E+00', '@', '0.00 "m"',
    '[Red]0.00', '"y"0', '_(* #,##0_)'].forEach(code =>
    assert.strictEqual(C.isDateFormatCode(code), false, '非日期格式代码 ' + code));

  // 序列号 -> 日期字符串（1900 闰年 bug、带时间、纯时间、date1904）
  assert.strictEqual(C.formatExcelSerial(1, { hasDate: true, hasTime: false }), '1900-01-01');
  assert.strictEqual(C.formatExcelSerial(59, { hasDate: true, hasTime: false }), '1900-02-28');
  assert.strictEqual(C.formatExcelSerial(60, { hasDate: true, hasTime: false }), '1900-02-29');
  assert.strictEqual(C.formatExcelSerial(61, { hasDate: true, hasTime: false }), '1900-03-01');
  assert.strictEqual(C.formatExcelSerial(45292, { hasDate: true, hasTime: false }), '2024-01-01');
  assert.strictEqual(C.formatExcelSerial(45292, { hasDate: true, hasTime: true }), '2024-01-01 00:00');
  assert.strictEqual(C.formatExcelSerial(45292.5, { hasDate: true, hasTime: true }), '2024-01-01 12:00');
  assert.strictEqual(C.formatExcelSerial(45292 + 1 / 86400, { hasDate: true, hasTime: true }), '2024-01-01 00:00:01');
  assert.strictEqual(C.formatExcelSerial(45292.5, { hasDate: true, hasTime: false }), '2024-01-01');
  assert.strictEqual(C.formatExcelSerial(0.5, { hasDate: false, hasTime: true }), '12:00');
  assert.strictEqual(C.formatExcelSerial(0.123, { hasDate: false, hasTime: true }), '02:57:07');
  assert.strictEqual(C.formatExcelSerial(43844, { hasDate: true, hasTime: false }, true), '2024-01-15');
  assert.strictEqual(C.formatExcelSerial(0, { hasDate: true, hasTime: false }, true), '1904-01-01');

  // 真实 XLSX：dates.xlsx 覆盖内置 14/20/22、自定义日期时间、引号/颜色伪日期、1900 闰年
  const dateSheets = await C.xlsxRead(fx('dates.xlsx'));
  assert.strictEqual(dateSheets.length, 1);
  assert.strictEqual(dateSheets[0].name, '日期测试');
  const dr = dateSheets[0].rows;
  assert.deepStrictEqual(dr[0], ['场景', '日期', '内置14', '内置22', '自定义带时间', '时间',
    '数值', '文本日期', 'ISO文本', '数字带m', '红色数字']);
  const expectDateRow = (idx, cells) => {
    assert.deepStrictEqual(dr[idx].slice(1, 6), cells, 'dates.xlsx 第 ' + (idx + 1) + ' 行');
  };
  expectDateRow(1, ['1900-01-01', '1900-01-01', '1900-01-01 00:00', '1900-01-01 00:00', '12:00']);
  expectDateRow(2, ['1900-02-28', '1900-02-28', '1900-02-28 00:00', '1900-02-28 00:00', '06:00']);
  expectDateRow(3, ['1900-02-29', '1900-02-29', '1900-02-29 00:00', '1900-02-29 00:00', '18:00']);
  expectDateRow(4, ['1900-03-01', '1900-03-01', '1900-03-01 00:00', '1900-03-01 00:00', '00:00']);
  expectDateRow(5, ['2024-01-01', '2024-01-01', '2024-01-01 12:00', '2024-01-01 18:00', '02:24']);
  expectDateRow(6, ['2024-01-15', '2024-01-15', '2024-01-15 09:05', '2024-01-15 09:05', '12:00']);
  expectDateRow(7, ['2024-03-05', '2024-03-05', '2024-03-05 14:30', '2024-03-05 14:30', '12:00']);
  expectDateRow(8, ['2024-03-05', '2024-03-05', '2024-03-05 14:30:45', '2024-03-05 14:30:45', '12:00']);
  // 普通数值、引号/颜色里的 m 不得误转
  assert.deepStrictEqual([dr[1][6], dr[2][6], dr[3][6], dr[4][6], dr[5][6], dr[6][6]],
    ['123.45', '42', '0', '-12.5', '0.1', '100']);
  assert.deepStrictEqual([dr[1][9], dr[5][9], dr[8][9]], ['7.5', '12.3', '3.75']);
  assert.deepStrictEqual([dr[1][10], dr[5][10], dr[8][10]], ['8.5', '45.6', '4.5']);
  // 文本日期保持原样（不静默改写）
  assert.deepStrictEqual([dr[1][7], dr[1][8], dr[5][7], dr[5][8], dr[8][7], dr[8][8]],
    ['03/04/2026', '2026-03-04', '1/2/2026 10:00', '2026-01-02 10:00', '03/04/2026 08:30', '2026-03-04 08:30']);

  // date1904 工作簿
  const macSheets = await C.xlsxRead(fx('dates-1904.xlsx'));
  const mr = macSheets[0].rows;
  assert.strictEqual(macSheets[0].name, '1904日期');
  assert.deepStrictEqual([mr[1][1], mr[2][1], mr[3][1], mr[4][1]], ['1904-01-01', '2024-01-15', '2024-03-05 14:30', '2028-01-02']);
  assert.strictEqual(mr[4][2], '40');

  // 多工作表 + 日期
  const multiSheets = await C.xlsxRead(fx('multi.xlsx'));
  assert.deepStrictEqual(multiSheets.map(s => s.name), ['一班', '二班']);
  assert.deepStrictEqual(multiSheets[0].rows[1], ['张三', '一班', '2024-01-15']);
  assert.deepStrictEqual(multiSheets[1].rows[1], ['二班', '李四', '82', '2024-02-01']);

  // ---------- 新增：歧义文本日期警告（不改值） ----------
  const ambTable = C.normalize(C.parseCSV(
    '日期,备注\n03/04/2026,ok\n2026-03-04,iso\n2024/1/5,yearfirst\n2026/13/40,bad\n3/3/2026,same\n04/03/2026 10:00,dt\n1/2/26,two\n'), true);
  const amb = C.detectAmbiguousDates(ambTable);
  assert.deepStrictEqual(amb.map(w => [w.row, w.col, w.value]),
    [[1, 0, '03/04/2026'], [6, 0, '04/03/2026 10:00'], [7, 0, '1/2/26']]);
  assert.strictEqual(amb[0].column, '日期');
  const sgTable = C.normalize(C.parseCSV(new TextDecoder().decode(fx('split-groups.csv'))), true);
  assert.deepStrictEqual(C.detectAmbiguousDates(sgTable).map(w => [w.row, w.value]),
    [[1, '03/04/2026'], [4, '3/4/2026']]);
  assert.deepStrictEqual(C.detectAmbiguousDates(C.normalize([['a']], true)), []);

  // ---------- 新增：合并报告 + 去重（向后兼容） ----------
  const rep = merged.report;
  assert.ok(rep, 'mergeTables 应返回 report');
  assert.strictEqual(rep.tableCount, 2);
  assert.strictEqual(rep.totalInputRows, 4);
  assert.strictEqual(rep.outputRows, 4);
  assert.strictEqual(rep.duplicatesRemoved, 0);
  assert.strictEqual(rep.dedupe, false);
  assert.strictEqual(rep.addSource, true);
  assert.deepStrictEqual(rep.columns, ['姓名', '班级', '备注', '分数']);
  assert.deepStrictEqual(rep.tables.map(t => [t.source, t.rows]), [['a.csv', 3], ['b.csv', 1]]);
  assert.deepStrictEqual(rep.tables[0].missingColumns, ['分数']);
  assert.deepStrictEqual(rep.tables[1].missingColumns, ['备注']);
  assert.deepStrictEqual(rep.tables[0].extraColumns, ['备注']);
  assert.deepStrictEqual(rep.tables[1].extraColumns, ['分数']);
  assert.strictEqual(C.mergeTables([], false).report.tableCount, 0);

  const dupTables = [
    { source: 'a.csv', header: ['姓名', '班级', '分数'], body: [['张三', '一班', '88'], ['李四', '二班', '76'], ['张三', '一班', '88']] },
    { source: 'b.csv', header: ['班级', '姓名', '分数'], body: [['一班', '张三', '88'], ['一班', '王五', '90']] },
  ];
  const deduped = C.mergeTables(dupTables, true, { dedupe: true });
  assert.deepStrictEqual(deduped.header, ['来源文件', '姓名', '班级', '分数']);
  assert.deepStrictEqual(deduped.body, [
    ['a.csv', '张三', '一班', '88'],
    ['a.csv', '李四', '二班', '76'],
    ['b.csv', '王五', '一班', '90'],
  ]);
  assert.strictEqual(deduped.report.duplicatesRemoved, 2);
  assert.strictEqual(deduped.report.outputRows, 3);
  assert.strictEqual(deduped.report.totalInputRows, 5);
  assert.strictEqual(deduped.report.dedupe, true);
  const notDeduped = C.mergeTables(dupTables, false);
  assert.strictEqual(notDeduped.body.length, 5);
  assert.strictEqual(notDeduped.report.duplicatesRemoved, 0);
  assert.strictEqual(notDeduped.report.dedupe, false);
  // 去重按对齐后的数据列比较，来源列不参与；缺列视为空
  const aligned = C.mergeTables([
    { source: 'x.csv', header: ['a'], body: [['k']] },
    { source: 'y.csv', header: ['b', 'a'], body: [['', 'k']] },
  ], false, { dedupe: true });
  assert.deepStrictEqual(aligned.body, [['k', '']]);
  assert.strictEqual(aligned.report.duplicatesRemoved, 1);

  // ---------- 新增：拆分明细与文件名冲突 ----------
  const groupTable = C.normalize([['姓名', '分组', '日期'], ['张三', 'a/b', '03/04/2026'],
    ['李四', 'a:b', 'x'], ['王五', 'a_b', 'y'], ['赵六', '', 'z']], true);
  const plan = C.splitPlan(groupTable, 'col', { colIndex: 1, format: 'xlsx', baseName: '名单' });
  assert.deepStrictEqual(plan.map(p => p.name),
    ['名单_a_b.xlsx', '名单_a_b_2.xlsx', '名单_a_b_3.xlsx', '名单_空值.xlsx']);
  assert.deepStrictEqual(plan.map(p => p.title), ['a/b', 'a:b', 'a_b', '空值']);
  assert.deepStrictEqual(plan.map(p => p.dataRows), [1, 1, 1, 1]);
  assert.deepStrictEqual(plan[0].rows[0], ['姓名', '分组', '日期']);
  const rowPlan = C.splitPlan(groupTable, 'rows', { rowsPerFile: 3, format: 'csv', baseName: '班级 成绩' });
  assert.deepStrictEqual(rowPlan.map(p => p.name), ['班级 成绩_第1份.csv', '班级 成绩_第2份.csv']);
  assert.deepStrictEqual(rowPlan.map(p => p.dataRows), [3, 1]);
  assert.deepStrictEqual(C.dedupeFileNames(['报告.xlsx', '报告.xlsx', '报告_2.xlsx', 'A.XLSX', 'a.xlsx']),
    ['报告.xlsx', '报告_2.xlsx', '报告_2_2.xlsx', 'A.XLSX', 'a_2.xlsx']);
  assert.strictEqual(C.safeFileName('a/b:c*?'), 'a_b_c__');
  assert.strictEqual(C.safeFileName('  报告/2026  '), '报告_2026');
  assert.strictEqual(C.safeFileName('   '), '未命名');
  const planZip = await C.unzip(C.zipStore(plan.map(p => ({
    name: p.name, data: new TextEncoder().encode(C.toCSV(p.rows)),
  }))));
  assert.strictEqual(planZip.size, 4);
  assert.ok(planZip.has('名单_a_b.xlsx'));
  assert.ok(planZip.has('名单_a_b_2.xlsx'));
  assert.ok(planZip.has('名单_a_b_3.xlsx'));

  console.log('ALL TESTS PASSED');
})().catch(e => { console.error(e); process.exit(1); });
