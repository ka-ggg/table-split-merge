/* 浏览器端到端自测：真实 Chromium + 真实点击 + 真实下载
 *
 * 运行方式（puppeteer-core 不在本仓库依赖里）：
 *   NODE_PATH=<puppeteer-core 所在 node_modules> \
 *   CHROME_PATH=<Chromium/Chrome 可执行文件> \
 *   node tests/browser.e2e.js
 *
 * 覆盖：桌面 1440×900 与移动 390×844。日期 fixture（openpyxl 3.1.5 生成的 dates.xlsx、
 * dates-1904.xlsx、multi.xlsx）上传后的预览/拆分导出/合并报告；按列值拆分清单与 ZIP 内容；
 * 多文件合并 + 去重数字核对；歧义日期警告；空表、仅表头、BOM/GBK CSV、重名分组、
 * 坏文件、ZIP 内重名、宽表横向滚动与页面不溢出。
 */
'use strict';

const http = require('http');
const fs = require('fs');
const os = require('os');
const path = require('path');
const assert = require('assert');

let puppeteer;
try {
  puppeteer = require('puppeteer-core');
} catch (e) {
  console.error('找不到 puppeteer-core。请设置 NODE_PATH 指向其 node_modules 后再运行。');
  process.exit(2);
}
const C = require('../core.js');

const ROOT = path.resolve(__dirname, '..');
const FIX = path.join(__dirname, 'fixtures');
const MIME = {
  '.html': 'text/html; charset=utf-8',
  '.js': 'text/javascript; charset=utf-8',
  '.csv': 'text/csv; charset=utf-8',
  '.xlsx': 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
};
const CHROME_CANDIDATES = [
  process.env.CHROME_PATH,
  '/home/hatch/.cache/puppeteer/chrome-headless-shell/linux-156.0.8078.47/chrome-headless-shell-linux64/chrome-headless-shell',
  '/usr/bin/chromium',
  '/usr/bin/chromium-browser',
  '/usr/bin/google-chrome',
  '/usr/bin/google-chrome-stable',
].filter(Boolean);

let checks = 0;
let browserCdp = null;
let activeBrowser = null;
function ok(cond, msg) {
  assert.ok(cond, msg);
  checks++;
}
function eq(actual, expected, msg) {
  assert.strictEqual(actual, expected, msg);
  checks++;
}
function deq(actual, expected, msg) {
  assert.deepStrictEqual(actual, expected, msg);
  checks++;
}
function includes(haystack, needle, msg) {
  assert.ok(String(haystack).includes(needle), (msg || '') + '：期望包含 ' + JSON.stringify(needle) + '，实际为 ' + JSON.stringify(String(haystack).slice(0, 500)));
  checks++;
}
const sleep = ms => new Promise(r => setTimeout(r, ms));
const fx = name => path.join(FIX, name);

function startServer() {
  return new Promise((resolve, reject) => {
    const server = http.createServer((req, res) => {
      let pathname;
      try { pathname = decodeURIComponent(new URL(req.url, 'http://localhost').pathname); }
      catch (e) { res.writeHead(400); res.end('bad request'); return; }
      if (pathname === '/favicon.ico') { res.writeHead(204); res.end(); return; }
      if (pathname === '/') pathname = '/index.html';
      const filePath = path.normalize(path.join(ROOT, pathname));
      if (!filePath.startsWith(ROOT + path.sep)) { res.writeHead(403); res.end('forbidden'); return; }
      fs.readFile(filePath, (err, data) => {
        if (err) { res.writeHead(404, { 'Content-Type': 'text/plain; charset=utf-8' }); res.end('not found: ' + pathname); return; }
        res.writeHead(200, {
          'Content-Type': MIME[path.extname(filePath).toLowerCase()] || 'application/octet-stream',
          'Cache-Control': 'no-store',
        });
        res.end(data);
      });
    });
    server.once('error', reject);
    server.listen(0, '127.0.0.1', () => resolve(server));
  });
}

async function waitSplitInfo(page, needle) {
  await page.waitForFunction((n) => {
    const el = document.getElementById('split-info');
    return el && el.textContent.includes(n);
  }, { timeout: 15000 }, needle);
}
async function waitMergeCards(page, count) {
  await page.waitForFunction((n) => document.querySelectorAll('#merge-list details').length === n,
    { timeout: 15000 }, count);
}
async function waitMergeInfo(page, needle) {
  await page.waitForFunction((n) => {
    const el = document.getElementById('merge-info');
    return el && el.textContent.includes(n);
  }, { timeout: 15000 }, needle);
}
async function waitPlanCount(page, count) {
  await page.waitForFunction((n) => document.querySelectorAll('#split-plan .plan-file').length === n,
    { timeout: 15000 }, count);
}

async function uploadSplit(page, name) {
  const input = await page.$('#split-file');
  await input.uploadFile(fx(name));
}
async function uploadMerge(page, names) {
  const input = await page.$('#merge-file');
  await input.uploadFile(...names.map(fx));
}
async function setInputValue(page, selector, value) {
  await page.$eval(selector, (el, v) => {
    el.value = v;
    el.dispatchEvent(new Event('input', { bubbles: true }));
  }, String(value));
}
async function tableHeader(page, selector) {
  return page.$$eval(selector + ' thead th', ths => ths.map(th => th.textContent));
}
async function tableRows(page, selector) {
  return page.$$eval(selector + ' tbody tr', trs => trs.map(tr =>
    Array.from(tr.children).map(td => td.textContent)));
}
async function planNames(page) {
  return page.$$eval('#split-plan .plan-file', els => els.map(el => el.textContent));
}
async function planMetas(page) {
  return page.$$eval('#split-plan .plan-meta', els => els.map(el => el.textContent));
}
async function cardTexts(page) {
  return page.$$eval('#merge-list details', els => els.map(el => el.textContent));
}
async function cardSummaries(page) {
  return page.$$eval('#merge-list details > summary', els => els.map(el => el.textContent));
}
async function isHidden(page, selector) {
  return page.$eval(selector, el => !el || el.classList.contains('hidden') || el.hidden);
}

async function setDownloadDir(page, dir) {
  try {
    if (!browserCdp) browserCdp = await page.browser().target().createCDPSession();
    await browserCdp.send('Browser.setDownloadBehavior', {
      behavior: 'allow', downloadPath: dir, eventsEnabled: true,
    });
    return;
  } catch (e) { /* 某些版本走 Page 域 */ }
  const session = await page.createCDPSession();
  await session.send('Page.setDownloadBehavior', { behavior: 'allow', downloadPath: dir });
}
async function newDownloadDir(page) {
  const dir = fs.mkdtempSync(path.join(os.tmpdir(), 'tsm-e2e-'));
  fs.chmodSync(dir, 0o755);
  await setDownloadDir(page, dir);
  return dir;
}
async function waitForDownload(dir, name) {
  const target = path.join(dir, name);
  const start = Date.now();
  while (Date.now() - start < 20000) {
    if (fs.existsSync(target) && !fs.existsSync(target + '.crdownload')) {
      await sleep(120);
      const st = fs.statSync(target);
      if (st.size > 0) return target;
    }
    await sleep(100);
  }
  throw new Error('下载超时：' + name + '；目录内容：' + (fs.existsSync(dir) ? fs.readdirSync(dir).join(', ') : '(无)'));
}

async function assertNoOverflow(page, label) {
  const info = await page.evaluate(() => {
    const vw = window.innerWidth;
    const offenders = [];
    document.querySelectorAll('.tabs button, .card, .sheet-card, .report, .warnbox, .plan-list, .btn').forEach(el => {
      const r = el.getBoundingClientRect();
      if (r.width > 0 && (r.right > vw + 1 || r.left < -1)) offenders.push(el.className || el.id || el.tagName);
    });
    return {
      sw: document.documentElement.scrollWidth, vw,
      offenders: Array.from(new Set(offenders)).slice(0, 10),
    };
  });
  ok(info.sw <= info.vw + 1, label + '：页面横向溢出 ' + JSON.stringify(info));
  deq(info.offenders, [], label + '：控件超出视口');
}

/* ---------- 流程 ---------- */

async function flowStatic(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  const footerLinks = await page.$$eval('footer a', as => as.map(a => a.href));
  ok(footerLinks.includes('https://ka-ggg.github.io/image-watermark/?utm_source=table-split-merge&utm_medium=footer'),
    '页脚应包含图片加水印互链（带 UTM）');
  const scripts = await page.$$eval('script[src]', ss => ss.map(s => s.getAttribute('src')));
  deq(scripts, ['core.js', '//gc.zgo.at/count.js'], '应加载 core.js 与 GoatCounter 统计脚本');
  const bodyText = await page.evaluate(() => document.body.textContent);
  const forbidden = '\u4e00\u6b21\u8fc7\u5ba1';
  ok(!bodyText.includes(forbidden), '页面不应出现「' + forbidden + '」文案');
  const tabsVisible = await page.evaluate(() => {
    const a = document.getElementById('tab-split').getBoundingClientRect();
    const b = document.getElementById('tab-merge').getBoundingClientRect();
    return a.width > 0 && b.width > 0 && a.right <= window.innerWidth + 1 && b.right <= window.innerWidth + 1;
  });
  ok(tabsVisible, '桌面/移动页签应可见且不超出视口');
}

async function flowDatesPreview(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'dates.xlsx');
  await waitSplitInfo(page, '8 行数据 × 11 列');
  eq((await tableHeader(page, '#split-preview')).length, 11, '日期 fixture 应预览 11 列');
  const rows = await tableRows(page, '#split-preview');
  eq(rows.length, 8, 'dates.xlsx 应预览 8 行数据');
  deq(rows[0].slice(0, 6),
    ['序列号1', '1900-01-01', '1900-01-01', '1900-01-01 00:00', '1900-01-01 00:00', '12:00'],
    '序列号 1 的日期预览');
  deq(rows[1].slice(0, 2), ['序列号59', '1900-02-28'], '序列号 59 不应受 1900 闰年 bug 影响');
  deq(rows[2].slice(0, 2), ['序列号60', '1900-02-29'], '序列号 60 按 Excel 虚构闰日显示');
  deq(rows[3].slice(0, 2), ['序列号61', '1900-03-01'], '序列号 61 应为 1900-03-01');
  deq(rows[4].slice(0, 6),
    ['序列号45292', '2024-01-01', '2024-01-01', '2024-01-01 12:00', '2024-01-01 18:00', '02:24'],
    '序列号 45292 的日期/时间预览');
  deq(rows[7].slice(0, 2), ['日期时间带秒', '2024-03-05'], '仅日期格式应只显示日期');
  eq(rows[7][3], '2024-03-05 14:30:45', '带秒的日期时间格式');
  eq(rows[0][6], '123.45', '普通数值不得被误转');
  eq(rows[5][9], '12.3', '引号里带 m 的数值格式不得被误判为日期');
  eq(rows[5][10], '45.6', '颜色格式 [Red] 不得被误判为日期');
  eq(rows[0][7], '03/04/2026', 'CSV/文本日期保持原值');
  eq(rows[0][8], '2026-03-04', 'ISO 文本日期保持原值');
  eq(await page.$eval('#split-preview thead th', th => getComputedStyle(th).position), 'sticky',
    '预览表头应吸顶');

  // 歧义日期警告：不静默改值，标黄 + 列名/行号提示
  eq(await page.$$eval('#split-warn li', els => els.length), 7, 'dates.xlsx 应提示 7 处歧义文本日期');
  const warnText = await page.$eval('#split-warn', el => el.textContent);
  includes(warnText, '「文本日期」第 1 行数据：03/04/2026');
  includes(warnText, '「ISO文本」第 3 行数据：04/03/2026');
  ok(!warnText.includes('2026/1/5'), '年在前格式不应当作歧义');
  eq(await page.$$eval('#split-preview .cell-warn', els => els.length), 7, '歧义单元格应标黄');

  deq(await planNames(page), ['dates_第1份.xlsx'], '默认按 100 行拆应只有 1 份');
  deq(await planMetas(page), ['8 行数据（含表头 9 行）'], '拆分明细应显示每份数据行数');
  eq(await isHidden(page, '#split-plan-wrap'), false, '拆分明细应在拆分前可见');
  eq(await page.$eval('#split-go', el => el.disabled), false, '有数据时拆分按钮应可用');
  await assertNoOverflow(page, '桌面 dates 预览');
}

async function flowMultiSheet(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'multi.xlsx');
  await waitSplitInfo(page, '2 行数据 × 3 列');
  eq(await isHidden(page, '#split-sheet-row'), false, '多工作表应显示工作表选择器');
  const opts = await page.$$eval('#split-sheet option', os => os.map(o => o.textContent));
  deq(opts, ['一班（2 行）', '二班（3 行）'], '工作表下拉应显示各表名与行数');
  deq(await tableHeader(page, '#split-preview'), ['姓名', '班级', '日期'], '第一个工作表表头');
  let rows = await tableRows(page, '#split-preview');
  deq(rows[0], ['张三', '一班', '2024-01-15'], '第一个工作表日期应转 ISO');
  deq(rows[1], ['王五', '一班', '2024-01-16'], '第二个日期单元格');
  eq(await isHidden(page, '#split-warn'), true, '多表 fixture 无歧义文本日期');

  await page.select('#split-sheet', '1');
  await waitSplitInfo(page, '3 行数据 × 4 列');
  deq(await tableHeader(page, '#split-preview'), ['班级', '姓名', '数学', '日期'], '切换工作表后表头应更新');
  rows = await tableRows(page, '#split-preview');
  eq(rows.length, 3, '二班应有 3 行数据');
  deq(rows[0], ['二班', '李四', '82', '2024-02-01'], '切换后的预览内容');
  deq(await planMetas(page), ['3 行数据（含表头 4 行）'], '切换工作表后拆分清单应更新');
}

async function flowSplitGroups(page, baseUrl, mobile) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'split-groups.csv');
  await waitSplitInfo(page, '5 行数据 × 3 列');
  ok((await page.$eval('#split-warn', el => el.textContent)).includes('03/04/2026'), 'CSV 歧义日期应提示');
  eq(await page.$$eval('#split-warn li', els => els.length), 2, 'split-groups 应有 2 处歧义提示');
  eq(await page.$$eval('#split-preview .cell-warn', els => els.length), 2, 'split-groups 应标黄 2 格');

  await page.click('input[name="split-mode"][value="col"]');
  await page.select('#split-col', '1');
  await waitPlanCount(page, 4);
  const names = await planNames(page);
  deq(names, ['split-groups_a_b.xlsx', 'split-groups_a_b_2.xlsx', 'split-groups_a_b_3.xlsx', 'split-groups_空值.xlsx'],
    'safeName 后重名分组应自动加 _2/_3');
  deq(await planMetas(page), [
    '2 行数据（含表头 3 行）', '1 行数据（含表头 2 行）',
    '1 行数据（含表头 2 行）', '1 行数据（含表头 2 行）',
  ], '按列值拆分的清单行数');
  eq(await isHidden(page, '#split-plan-wrap'), false, '拆分清单应可见');

  const dir = await newDownloadDir(page);
  await page.click('#split-go');
  const zipFile = await waitForDownload(dir, 'split-groups_拆分结果.zip');
  includes(await page.$eval('#split-info', el => el.textContent), '已拆成 4 份', '拆分后信息应显示 4 份');
  includes(await page.$eval('#done-summary', el => el.textContent), '拆分完成：生成 4 份，共 5 行数据', '拆分完成摘要');
  const entries = await C.unzip(new Uint8Array(fs.readFileSync(zipFile)));
  eq(entries.size, 4, 'ZIP 内应有 4 个文件且不互相覆盖');
  deq(Array.from(entries.keys()).sort(), names.slice().sort(), 'ZIP 内文件名应与清单一致');
  const a1 = await C.xlsxRead(entries.get('split-groups_a_b.xlsx'));
  deq(a1[0].rows[0], ['姓名', '分组', '日期'], 'ZIP 内 XLSX 表头');
  deq(a1[0].rows[1], ['张三', 'a/b', '03/04/2026'], 'ZIP 内 XLSX 第一行（分组 a/b）');
  deq(a1[0].rows[2], ['赵六', 'a/b', '3/4/2026'], 'ZIP 内 XLSX 第二行日期保持原值');
  const emptyGroup = await C.xlsxRead(entries.get('split-groups_空值.xlsx'));
  deq(emptyGroup[0].rows[1], ['钱七', '', '2026/13/40'], '空值分组文件名与内容');
  await assertNoOverflow(page, (mobile ? '移动' : '桌面') + ' 拆分清单/下载后');
}

async function flowRowSplitDates(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'dates.xlsx');
  await waitSplitInfo(page, '8 行数据 × 11 列');
  await setInputValue(page, '#split-n', 4);
  await waitPlanCount(page, 2);
  deq(await planNames(page), ['dates_第1份.xlsx', 'dates_第2份.xlsx'], '按 4 行拆应生成 2 份');
  deq(await planMetas(page), ['4 行数据（含表头 5 行）', '4 行数据（含表头 5 行）'], '每份 4 行数据');

  const dir = await newDownloadDir(page);
  await page.click('#split-go');
  const zipFile = await waitForDownload(dir, 'dates_拆分结果.zip');
  const entries = await C.unzip(new Uint8Array(fs.readFileSync(zipFile)));
  eq(entries.size, 2, 'dates ZIP 应有 2 个文件');
  const p1 = await C.xlsxRead(entries.get('dates_第1份.xlsx'));
  const p2 = await C.xlsxRead(entries.get('dates_第2份.xlsx'));
  eq(p1.length, 1, '每份输出为单工作表');
  deq(p1[0].rows[0], ['场景', '日期', '内置14', '内置22', '自定义带时间', '时间', '数值', '文本日期', 'ISO文本', '数字带m', '红色数字'],
    '拆分输出 XLSX 表头');
  eq(p1[0].rows.length, 5, '第 1 份应含表头 + 4 行数据');
  deq(p1[0].rows[1].slice(0, 3), ['序列号1', '1900-01-01', '1900-01-01'], '第 1 份日期已写为 ISO 文本');
  deq(p1[0].rows[4].slice(0, 2), ['序列号61', '1900-03-01'], '第 1 份最后一行日期');
  eq(p1[0].rows[1][6], '123.45', '数值单元格导出后仍可求和（数值）');
  deq(p2[0].rows[1].slice(0, 3), ['序列号45292', '2024-01-01', '2024-01-01'], '第 2 份第一行');
  eq(p2[0].rows[1][3], '2024-01-01 12:00', '第 2 份日期时间');
  eq(p2[0].rows[1][5], '02:24', '第 2 份纯时间');
  eq(p2[0].rows[4][3], '2024-03-05 14:30:45', '秒非零时保留秒');
  eq(p2[0].rows[4][6], '300', '普通数值保持数值');
}

async function flowPreviewLimits(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'many.csv');
  await waitSplitInfo(page, '35 行数据 × 5 列');
  eq((await tableRows(page, '#split-preview')).length, 20, '拆分预览只显示前 20 行');
  includes(await page.$eval('#split-preview', el => el.textContent), '仅预览前 20 行，共 35 行数据。');
  eq(await isHidden(page, '#split-warn'), true, 'many.csv 的 ISO 日期不应产生歧义警告');
  const scroll = await page.$eval('#split-preview .table-wrap', el => ({ sh: el.scrollHeight, ch: el.clientHeight }));
  ok(scroll.sh > scroll.ch, '20 行预览应可在容器内纵向滚动');
  deq(await planNames(page), ['many_第1份.xlsx'], '默认每份 100 行只有一份');
  deq(await planMetas(page), ['35 行数据（含表头 36 行）']);
  await setInputValue(page, '#split-n', 10);
  await waitPlanCount(page, 4);
  deq(await planNames(page), ['many_第1份.xlsx', 'many_第2份.xlsx', 'many_第3份.xlsx', 'many_第4份.xlsx'],
    '按 10 行拆应列出 4 份');
  deq(await planMetas(page), [
    '10 行数据（含表头 11 行）', '10 行数据（含表头 11 行）',
    '10 行数据（含表头 11 行）', '5 行数据（含表头 6 行）',
  ], '预览清单行数应随每份行数实时更新');
}

async function flowMerge(page, baseUrl, mobile) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.click('#tab-merge');
  await uploadMerge(page, ['merge-a.csv', 'merge-b.csv', 'merge-c.csv']);
  await waitMergeCards(page, 3);
  deq(await cardSummaries(page), [
    'merge-a.csv — 3 行 × 4 列', 'merge-b.csv — 3 行 × 4 列', 'merge-c.csv — 1 行 × 3 列',
  ], '每个输入文件应有行数/列数摘要');
  eq(await page.$eval('#merge-list details', el => el.open), true, '首个输入表应默认展开预览');

  const cards = await cardTexts(page);
  includes(cards[0], '缺少（其他表有）：备注');
  includes(cards[1], '缺少（其他表有）：备注');
  includes(cards[2], '缺少（其他表有）：');
  includes(cards[2], '日期');
  includes(cards[2], '分数');
  includes(cards[2], '独有（其他表没有）：');
  includes(cards[2], '备注');
  ok(!cards[0].includes('独有（其他表没有）'), 'merge-a 不应有独有列');
  includes(cards[0], '歧义日期（未改原值）');
  ok(!cards[2].includes('歧义日期（未改原值）'), 'merge-c 无文本日期，不应有警告');
  deq(await page.$$eval('#merge-list details', els => els.map(el => el.querySelectorAll('tbody tr').length)),
    [3, 3, 1], '输入表卡片最多预览前 10 行（本 fixture 行数少）');

  deq(await tableHeader(page, '#merge-preview'), ['来源文件', '姓名', '班级', '日期', '分数', '备注'],
    '合并结果表头应为列并集 + 来源列');
  let rows = await tableRows(page, '#merge-preview');
  eq(rows.length, 7, '未去重时合并预览应有 7 行');
  deq(rows[0], ['merge-a.csv', '张三', '一班', '03/04/2026', '88', ''], '合并第一条数据');
  deq(rows[3], ['merge-b.csv', '张三', '一班', '03/04/2026', '88', ''], '跨文件重复行（未去重时保留）');
  eq(await page.$$eval('#merge-preview .cell-warn', els => els.length), 3, '合并预览应标黄 3 处歧义日期');
  eq(await page.$$eval('#merge-warn li', els => els.length), 3, '合并结果应提示 3 处歧义日期');
  eq(await page.$eval('#merge-info', el => el.textContent), '3 张表，共 7 行 → 输出 7 行 · 5 列',
    '合并信息应显示输入/输出/列数');
  const report = await page.$eval('#merge-report', el => el.textContent);
  includes(report, '合并报告');
  includes(report, '输入：3 张表，共 7 行数据');
  includes(report, '输出：7 行（未开启去重）');
  includes(report, '列并集（5）：姓名、班级、日期、分数、备注');
  includes(report, 'merge-a.csv：3 行；缺少：备注');
  includes(report, 'merge-c.csv：1 行；缺少：日期、分数；独有：备注');
  eq(await page.$eval('#merge-go', el => el.disabled), false, '有数据时合并按钮应可用');

  await page.click('#merge-dedupe');
  await page.waitForFunction(() => document.getElementById('merge-report').textContent.includes('删除重复 2 行'),
    { timeout: 10000 });
  eq(await page.$eval('#merge-info', el => el.textContent), '3 张表，共 7 行 → 输出 5 行（去重 2） · 5 列',
    '开启去重后合并信息');
  includes(await page.$eval('#merge-report', el => el.textContent), '输出：5 行，删除重复 2 行');
  rows = await tableRows(page, '#merge-preview');
  eq(rows.length, 5, '去重后只剩 5 行');
  deq(rows[0], ['merge-a.csv', '张三', '一班', '03/04/2026', '88', ''], '去重保留第一条');
  deq(rows[1], ['merge-a.csv', '王五', '一班', '2026-01-05', '91', ''], '去重保留非重复行');
  deq(rows[2], ['merge-b.csv', '李四', '二班', '2026-01-06', '76', '']);
  deq(rows[3], ['merge-b.csv', '赵六', '二班', '2026-01-07', '99', '']);
  deq(rows[4], ['merge-c.csv', '张三', '一班', '', '', '补录'], '来源列不参与去重比较（merge-c 的备注行保留）');
  eq(await page.$$eval('#merge-warn li', els => els.length), 1, '去重后歧义日期提示应为 1 处');
  deq(await page.$$eval('#merge-list details', els => els.length), 3, '去重不应重建输入表卡片');

  await page.select('#merge-fmt', 'csv');
  const dir = await newDownloadDir(page);
  await page.click('#merge-go');
  const csvFile = await waitForDownload(dir, '合并结果.csv');
  const csvRows = C.parseCSV(new TextDecoder('utf-8').decode(new Uint8Array(fs.readFileSync(csvFile))));
  deq(csvRows[0], ['来源文件', '姓名', '班级', '日期', '分数', '备注'], 'CSV 输出表头');
  eq(csvRows.length, 6, 'CSV 输出应为表头 + 5 行去重结果');
  deq(csvRows[1], ['merge-a.csv', '张三', '一班', '03/04/2026', '88', ''], 'CSV 输出第一条');
  deq(csvRows[5], ['merge-c.csv', '张三', '一班', '', '', '补录'], 'CSV 输出去重后末条');
  includes(await page.$eval('#done-summary', el => el.textContent),
    '合并完成：3 张表、7 行输入 → 输出 5 行（去重删除 2 行）', '下载后应在页面看到摘要');
  includes(await page.$eval('#merge-report', el => el.textContent), '删除重复 2 行', '下载后报告仍在页面');
  await assertNoOverflow(page, (mobile ? '移动' : '桌面') + ' 合并卡片/报告/下载后');
}

async function flowMergeMultiSheet(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.click('#tab-merge');
  await uploadMerge(page, ['multi.xlsx']);
  await waitMergeCards(page, 2);
  deq(await cardSummaries(page), [
    'multi.xlsx / 一班 — 2 行 × 3 列', 'multi.xlsx / 二班 — 3 行 × 4 列',
  ], 'XLSX 多工作表应各自成为一张输入表');
  const cards = await cardTexts(page);
  includes(cards[0], '缺少（其他表有）：数学');
  includes(cards[1], '独有（其他表没有）：数学');
  includes(cards[0], '2024-01-15');
  deq(await tableHeader(page, '#merge-preview'), ['来源文件', '姓名', '班级', '日期', '数学'],
    '多工作表合并的列并集');
  const rows = await tableRows(page, '#merge-preview');
  eq(rows.length, 5, '多工作表合并应有 5 行');
  deq(rows[0], ['multi.xlsx / 一班', '张三', '一班', '2024-01-15', ''], '一班日期已转 ISO');
  deq(rows[2], ['multi.xlsx / 二班', '李四', '二班', '2024-02-01', '82'], '二班首行');
  eq(await isHidden(page, '#merge-warn'), true, '日期已转换，不应有歧义日期警告');
  eq(await page.$$eval('#merge-preview .cell-warn', els => els.length), 0);
  includes(await page.$eval('#merge-report', el => el.textContent), '输入：2 张表，共 5 行数据');
  includes(await page.$eval('#merge-report', el => el.textContent), '列并集（4）：姓名、班级、日期、数学');
  await assertNoOverflow(page, '多工作表合并');
}

async function flowMergeLimits(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.click('#tab-merge');
  await uploadMerge(page, ['many.csv', 'merge-a.csv']);
  await waitMergeCards(page, 2);
  deq(await page.$$eval('#merge-list details', els => els.map(el => el.querySelectorAll('tbody tr').length)),
    [10, 3], '输入表卡片预览最多 10 行');
  includes(await page.$eval('#merge-list details', el => el.textContent), '仅预览前 10 行，共 35 行数据。');
  eq((await tableRows(page, '#merge-preview')).length, 20, '合并结果预览最多 20 行');
  includes(await page.$eval('#merge-preview', el => el.textContent), '仅预览前 20 行，共 38 行数据。');
  includes(await page.$eval('#merge-info', el => el.textContent), '2 张表，共 38 行 → 输出 38 行');
  const report = await page.$eval('#merge-report', el => el.textContent);
  includes(report, 'many.csv：35 行；独有：序号');
  includes(report, 'merge-a.csv：3 行；缺少：序号');
}

async function flowEdges(page, baseUrl) {
  // 空表
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'empty.csv');
  await waitSplitInfo(page, '空表');
  eq(await page.$eval('#split-go', el => el.disabled), true, '空表时拆分按钮应禁用');
  includes(await page.$eval('#split-preview', el => el.textContent), '空表');
  eq(await isHidden(page, '#split-plan-wrap'), true, '空表不应显示拆分清单');
  eq(await page.$eval('#split-err', el => el.textContent), '', '空表不应报错');

  // 只有表头
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'headers-only.csv');
  await waitSplitInfo(page, '0 行数据 × 2 列');
  eq(await page.$eval('#split-go', el => el.disabled), true, '仅表头时拆分按钮应禁用');
  includes(await page.$eval('#split-preview', el => el.textContent), '（只有表头，没有数据行）');
  eq(await isHidden(page, '#split-plan-wrap'), true, '仅表头不应显示拆分清单');

  // 带 BOM 的 CSV
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'bom.csv');
  await waitSplitInfo(page, '2 行数据 × 2 列');
  let rows = await tableRows(page, '#split-preview');
  deq(rows[0], ['张三', '北京'], 'BOM CSV 中文应正常');
  eq(await page.$eval('#split-go', el => el.disabled), false);

  // GBK 编码 CSV
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'gbk.csv');
  await waitSplitInfo(page, '2 行数据 × 2 列');
  rows = await tableRows(page, '#split-preview');
  deq(rows[0], ['张三', '北京'], 'GBK CSV 中文应正常');
  deq(rows[1], ['李四', '上海'], 'GBK CSV 第二行');

  // 损坏/伪造的 XLSX：人话报错，不崩
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'not-a-table.xlsx');
  await page.waitForFunction(() => document.getElementById('split-err').textContent.length > 0,
    { timeout: 15000 });
  const err = await page.$eval('#split-err', el => el.textContent);
  includes(err, '无法读取「not-a-table.xlsx」');
  includes(err, 'XLSX');
  eq(await page.$eval('#split-go', el => el.disabled), true, '坏文件时拆分按钮应禁用');

  // 合并时坏文件被跳过，好的文件继续
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.click('#tab-merge');
  await uploadMerge(page, ['merge-a.csv', 'not-a-table.xlsx']);
  await waitMergeCards(page, 1);
  await page.waitForFunction(() => document.getElementById('merge-err').textContent.length > 0,
    { timeout: 15000 });
  includes(await page.$eval('#merge-err', el => el.textContent), '部分文件没有读入：');
  includes(await page.$eval('#merge-err', el => el.textContent), 'not-a-table.xlsx');
  includes(await page.$eval('#merge-report', el => el.textContent), '输入：1 张表，共 3 行数据');
  eq(await page.$eval('#merge-go', el => el.disabled), false, '仍有可用输入时合并按钮应可用');

  // 合并空表 + 仅表头：不崩，禁用按钮
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.click('#tab-merge');
  await uploadMerge(page, ['empty.csv', 'headers-only.csv']);
  await waitMergeCards(page, 2);
  deq(await cardSummaries(page), ['empty.csv — 0 行 × 0 列', 'headers-only.csv — 0 行 × 2 列'],
    '空表/仅表头输入卡片摘要');
  eq(await page.$eval('#merge-go', el => el.disabled), true, '没有任何数据行时合并按钮应禁用');
  includes(await page.$eval('#merge-report', el => el.textContent), '输入：2 张表，共 0 行数据');
  includes(await page.$eval('#merge-preview', el => el.textContent), '（只有表头，没有数据行）');
  eq(await page.$eval('#merge-err', el => el.textContent), '', '空输入不应报错');
}

async function flowWide(page, baseUrl, mobile) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await uploadSplit(page, 'wide.csv');
  await waitSplitInfo(page, '3 行数据 × 12 列');
  const wide = await page.$eval('#split-preview .table-wrap', el => ({ sw: el.scrollWidth, cw: el.clientWidth }));
  ok(wide.sw > wide.cw, '12 列宽表应横向滚动而不是撑破布局：' + JSON.stringify(wide));
  deq(await tableHeader(page, '#split-preview'), ['编号', '姓名', '学院', '专业', '班级', '学号', '手机号', '邮箱', '宿舍', '城市', '日期', '备注'],
    '宽表表头完整');
  await assertNoOverflow(page, (mobile ? '移动' : '桌面') + ' 宽表拆分预览');

  await page.click('#tab-merge');
  await uploadMerge(page, ['wide.csv']);
  await waitMergeCards(page, 1);
  const wideCard = await page.$eval('#merge-list .table-wrap', el => ({ sw: el.scrollWidth, cw: el.clientWidth }));
  ok(wideCard.sw > wideCard.cw, '合并卡片里的宽表也应横向滚动');
  await assertNoOverflow(page, (mobile ? '移动' : '桌面') + ' 宽表合并卡片');
}

async function flowPrefs(page, baseUrl) {
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  await page.select('#split-fmt', 'csv');
  await page.select('#merge-fmt', 'csv');
  await page.goto(baseUrl, { waitUntil: 'networkidle0' });
  eq(await page.$eval('#split-fmt', el => el.value), 'csv', '应记住上次拆分输出格式');
  eq(await page.$eval('#merge-fmt', el => el.value), 'csv', '应记住上次合并输出格式');
}

/* ---------- 运行 ---------- */

(async () => {
  const chrome = CHROME_CANDIDATES.find(p => fs.existsSync(p));
  if (!chrome) {
    console.error('找不到 Chromium。请用 CHROME_PATH 指定可执行文件。');
    process.exit(2);
  }
  const server = await startServer();
  const baseUrl = 'http://127.0.0.1:' + server.address().port + '/index.html';
  const viewports = [
    { name: '桌面 1440×900', width: 1440, height: 900, mobile: false },
    { name: '移动 390×844', width: 390, height: 844, mobile: true },
  ];
  let steps = 0;
  try {
    for (const vp of viewports) {
      console.log('\n== ' + vp.name + ' ==');
      browserCdp = null;
      const browser = await puppeteer.launch({
        headless: 'new', executablePath: chrome,
        args: ['--no-sandbox', '--disable-gpu', '--disable-dev-shm-usage'],
      });
      activeBrowser = browser;
      const page = await browser.newPage();
      await page.setViewport({ width: vp.width, height: vp.height, isMobile: vp.mobile, hasTouch: vp.mobile, deviceScaleFactor: 1 });
      const pageErrors = [], consoleErrors = [];
      page.on('pageerror', e => pageErrors.push(String(e && e.message || e)));
      page.on('console', m => { if (m.type() === 'error') consoleErrors.push(m.text()); });

      async function step(name, fn) {
        const before = checks;
        process.stdout.write('  - ' + name + ' ... ');
        await fn();
        steps++;
        console.log('ok (' + (checks - before) + ' 项断言)');
      }

      await page.goto(baseUrl, { waitUntil: 'networkidle0' });
      await page.evaluate(() => { try { localStorage.clear(); } catch (e) {} });
      await step('静态检查（页脚互链、脚本、文案）', () => flowStatic(page, baseUrl));
      await step('日期 XLSX 预览（1900 闰年/序列号/1904 不在此流程）', () => flowDatesPreview(page, baseUrl));
      await step('XLSX 多工作表切换预览', () => flowMultiSheet(page, baseUrl));
      await step('按列值拆分：清单/重名/歧义警告/ZIP 内容', () => flowSplitGroups(page, baseUrl, vp.mobile));
      await step('按行数拆分：清单与导出日期 ISO', () => flowRowSplitDates(page, baseUrl));
      await step('预览 20 行上限与清单实时更新', () => flowPreviewLimits(page, baseUrl));
      await step('多文件合并：列差异/报告/去重/CSV 下载', () => flowMerge(page, baseUrl, vp.mobile));
      await step('XLSX 多工作表合并 + 日期转换', () => flowMergeMultiSheet(page, baseUrl));
      await step('合并预览 10/20 行上限', () => flowMergeLimits(page, baseUrl));
      await step('宽表横向滚动/页面不溢出', () => flowWide(page, baseUrl, vp.mobile));
      if (!vp.mobile) {
        await step('边界：空表/仅表头/BOM/GBK/坏文件', () => flowEdges(page, baseUrl));
        await step('记住上次输出格式', () => flowPrefs(page, baseUrl));
      }
      eq(pageErrors.length, 0, vp.name + ' 页面 JS 异常：' + pageErrors.join('；'));
      deq(consoleErrors, [], vp.name + ' 控制台错误');
      await browser.close();
      activeBrowser = null;
    }
    console.log('\nALL E2E TESTS PASSED：' + steps + ' 个流程，' + checks + ' 项断言');
  } catch (e) {
    console.error('\nE2E FAILED 已通过 ' + steps + ' 个流程 / ' + checks + ' 项断言：');
    console.error(e && e.stack || e);
    if (activeBrowser) { try { await activeBrowser.close(); } catch (_) {} }
    process.exit(1);
  } finally {
    server.close();
  }
})();
