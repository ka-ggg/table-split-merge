# 表格拆分 / 合并工具

免费在线小工具：把一张表按行数拆、按班级/部门等列值拆，或把多张 CSV / XLSX 按表头对齐合并成一张。

**在线使用：https://ka-ggg.github.io/table-split-merge/**

## 特点

- **文件不上传**：纯浏览器本地处理（零依赖的原生 JS），断网打开页面后也能用。
- **拆分**：按行数（每份自动带表头）或按某列的值（如班级、部门、地区）拆，结果打包 ZIP 下载，也可逐份单独下载。
- **合并**：多张表按表头名称对齐，列顺序不同没关系，缺失的列自动留空；可选加「来源文件」列。XLSX 多个工作表会全部参与合并。
- **格式**：输入 CSV / TSV / XLSX（CSV 自动识别 UTF-8 与 GBK 编码）；输出 XLSX 或 CSV（带 BOM，Excel 打开中文不乱码）。
- 纯数字导出 XLSX 时写为数值可直接求和；带前导零的编号（如 001）保持文本。

## 已知限制

- 不支持旧版 .xls，请先另存为 .xlsx 或 CSV。
- 日期单元格按原始数值读取，可能显示为数字，建议先把日期列转成文本。
- 公式单元格取文件里保存的计算结果，不重新计算。

## 本地运行

直接用浏览器打开 `index.html` 即可（`core.js` 为核心逻辑）。核心逻辑自测：

```bash
node tests/core.test.js
```

## 关于作者

作者是一名高二在读学生，负责提需求与验收；本工具主要由 AI（Muse）协助完成，在此致谢。本文案亦由 Muse 撰写，内容属实。

同系列工具：[表格清洗小工具 table-cleaner](https://ka-ggg.github.io/table-cleaner/)

## License

MIT

## 同系列微工具

- [表格清洗](https://ka-ggg.github.io/table-cleaner/)
- [证件照换底色](https://ka-ggg.github.io/id-photo-bg/)
- [图片压缩/格式转换](https://ka-ggg.github.io/image-compress/)
