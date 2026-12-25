#!/usr/bin/env python3
"""生成 core.test.js / browser.e2e.js 使用的真实 XLSX 与 CSV 小样本。

用法：/home/hatch/tc-venv/bin/python tests/fixtures/make_fixtures.py
依赖：openpyxl 3.1.5（写入 xl/styles.xml 的 numFmts / cellXfs 与 1904 日期系统）。
"""
from datetime import date, datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.utils.datetime import CALENDAR_MAC_1904

OUT = Path(__file__).resolve().parent


def apply_formats(ws, formats):
    """formats: {column_letter: number_format}，对已写入的非空单元格按列套用。"""
    for row in ws.iter_rows():
        for cell in row:
            if cell.value is not None and cell.column_letter in formats:
                cell.number_format = formats[cell.column_letter]


def make_dates():
    wb = Workbook()
    ws = wb.active
    ws.title = '日期测试'
    ws.append(['场景', '日期', '内置14', '内置22', '自定义带时间', '时间', '数值',
               '文本日期', 'ISO文本', '数字带m', '红色数字'])
    rows = [
        ['序列号1', 1, 1, 1, 1, 0.5, 123.45, '03/04/2026', '2026-03-04', 7.5, 8.5],
        ['序列号59', 59, 59, 59, 59, 0.25, 42, '3/4/2026', '2026/1/5', 6.5, 5.5],
        ['序列号60', 60, 60, 60, 60, 0.75, 0, '2026-03-04', '04/03/2026', 4.5, 3.5],
        ['序列号61', 61, 61, 61, 61, 0, -12.5, '01/02/26', '2026-01-02', 2.5, 1.5],
        ['序列号45292', 45292, 45292, 45292.5, 45292.75, 0.1, 0.1,
         '1/2/2026 10:00', '2026-01-02 10:00', 12.3, 45.6],
        ['日期对象', date(2024, 1, 15), date(2024, 1, 15),
         datetime(2024, 1, 15, 9, 5), datetime(2024, 1, 15, 9, 5), 0.5, 100,
         '2024-01-15', '2024-01-15', 12.3, 45.6],
        ['日期时间对象', datetime(2024, 3, 5, 14, 30), datetime(2024, 3, 5, 14, 30),
         datetime(2024, 3, 5, 14, 30), datetime(2024, 3, 5, 14, 30), 0.5, 200,
         '03/04/2026', '2026-03-04', 1.25, 2.5],
        ['日期时间带秒', datetime(2024, 3, 5, 14, 30, 45), datetime(2024, 3, 5, 14, 30, 45),
         datetime(2024, 3, 5, 14, 30, 45), datetime(2024, 3, 5, 14, 30, 45), 0.5, 300,
         '03/04/2026 08:30', '2026-03-04 08:30', 3.75, 4.5],
    ]
    for row in rows:
        ws.append(row)
    apply_formats(ws, {
        'B': 'yyyy-mm-dd',
        'C': 'mm-dd-yy',            # 内置 14
        'D': 'm/d/yy h:mm',         # 内置 22
        'E': 'yyyy-mm-dd hh:mm',    # 自定义日期时间
        'F': 'h:mm',                # 内置 20（纯时间）
        'G': '0.00',
        'J': '0.00 "m"',            # 引号里的 m 不是日期
        'K': '[Red]0.00',           # 方括号颜色不是日期
    })
    wb.save(OUT / 'dates.xlsx')


def make_dates_1904():
    wb = Workbook()
    wb.epoch = CALENDAR_MAC_1904
    ws = wb.active
    ws.title = '1904日期'
    ws.append(['场景', '日期', '数值'])
    ws.append(['mac 1904 起点', 0, 10])
    ws.append(['日期对象', date(2024, 1, 15), 20])
    ws.append(['日期时间', datetime(2024, 3, 5, 14, 30), 30])
    ws.append(['普通数值', 45292, 40])
    apply_formats(ws, {'B': 'yyyy-mm-dd', 'C': '0.00'})
    ws['B4'].number_format = 'yyyy-mm-dd hh:mm'
    wb.save(OUT / 'dates-1904.xlsx')


def make_multi():
    wb = Workbook()
    ws = wb.active
    ws.title = '一班'
    ws.append(['姓名', '班级', '日期'])
    ws.append(['张三', '一班', date(2024, 1, 15)])
    ws.append(['王五', '一班', date(2024, 1, 16)])
    ws2 = wb.create_sheet('二班')
    ws2.append(['班级', '姓名', '数学', '日期'])
    ws2.append(['二班', '李四', 82, date(2024, 2, 1)])
    ws2.append(['二班', '赵六', 77, date(2024, 2, 2)])
    ws2.append(['二班', '钱七', 68, date(2024, 2, 3)])
    wb.save(OUT / 'multi.xlsx')


def make_csvs():
    (OUT / 'split-groups.csv').write_text(
        '姓名,分组,日期\n'
        '张三,a/b,03/04/2026\n'
        '李四,a:b,2026-01-05\n'
        '王五,a_b,2024/1/5\n'
        '赵六,a/b,3/4/2026\n'
        '钱七,,2026/13/40\n',
        encoding='utf-8-sig', newline='')
    (OUT / 'merge-a.csv').write_text(
        '姓名,班级,日期,分数\n'
        '张三,一班,03/04/2026,88\n'
        '王五,一班,2026-01-05,91\n'
        '张三,一班,03/04/2026,88\n',
        encoding='utf-8', newline='')
    (OUT / 'merge-b.csv').write_text(
        '分数,姓名,班级,日期\n'
        '88,张三,一班,03/04/2026\n'
        '76,李四,二班,2026-01-06\n'
        '99,赵六,二班,2026-01-07\n',
        encoding='utf-8', newline='')
    (OUT / 'merge-c.csv').write_text(
        '姓名,班级,备注\n'
        '张三,一班,补录\n',
        encoding='utf-8', newline='')
    (OUT / 'bom.csv').write_text(
        '姓名,城市\n张三,北京\n李四,上海\n', encoding='utf-8-sig', newline='')
    (OUT / 'gbk.csv').write_bytes(
        '姓名,城市\n张三,北京\n李四,上海\n'.encode('gbk'))
    (OUT / 'headers-only.csv').write_text('姓名,班级\n', encoding='utf-8', newline='')
    (OUT / 'empty.csv').write_bytes(b'')
    (OUT / 'not-a-table.xlsx').write_bytes(b'this is not an xlsx file\n')
    # 35 行：预览只显示前 20 行（合并卡片前 10 行），并用于拆分预览清单
    many = ['序号,姓名,班级,日期,分数']
    for i in range(1, 36):
        many.append(f'{i},学生{i:02d},{"一班" if i % 2 else "二班"},2026-01-{(i % 28) + 1:02d},{60 + (i % 40)}')
    (OUT / 'many.csv').write_text('\n'.join(many) + '\n', encoding='utf-8', newline='')
    # 12 列宽表：检查宽表横向滚动、页面不溢出
    (OUT / 'wide.csv').write_text(
        '编号,姓名,学院,专业,班级,学号,手机号,邮箱,宿舍,城市,日期,备注\n'
        '1,张三,计算机科学与技术学院,软件工程,软件2401,2024010101,13800000001,zhangsan@example.com,东区3号楼502,北京,2026-01-05,第一行备注\n'
        '2,李四,经济与管理学院,会计学,会计2402,2024010102,13800000002,lisi@example.com,西区1号楼101,上海,2026-01-06,第二行备注\n'
        '3,王五,外国语学院,英语,英语2403,2024010103,13800000003,wangwu@example.com,南区2号楼203,广州,2026-01-07,第三行备注\n',
        encoding='utf-8', newline='')


if __name__ == '__main__':
    make_dates()
    make_dates_1904()
    make_multi()
    make_csvs()
    for p in sorted(OUT.glob('*')):
        if p.suffix in {'.xlsx', '.csv'}:
            print(f'{p.name}: {p.stat().st_size} bytes')
