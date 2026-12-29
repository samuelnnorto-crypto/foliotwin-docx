# FolioTwin

[**Open the demo**](https://samuelnnorto-crypto.github.io/foliotwin-docx/) · [One-page case study](docs/case.pdf) · [Offline ZIP](https://github.com/samuelnnorto-crypto/foliotwin-docx/archive/refs/heads/main.zip) · [简体中文](#简体中文)

A diagram specifies a 60 mm offset. The Chinese text says 80 mm. **FolioTwin** separates Word layout work from bilingual review so that a formatting pass never silently changes a measurement.

![A bilingual sensor guide beside the formatting controls and three flagged pairs](docs/review.png)

## Try the two passes

1. Switch between **Original** and **Formatted**. Try the compact profile and toggle the table, text and caption rules. The preview illustrates styles. The native DOCX is the deliverable.
2. Save a formatted copy. In the supplied example, 14 paragraph and table-cell pairs include three deliberately seeded differences. The first pass leaves their text untouched.
3. Choose a finding, compare the reference and fill in the proposed sample correction. **Save & recheck** changes that Chinese paragraph. Repeat for the figure number and the placeholder. Use **Undo** to go back.
4. Download the DOCX and QA report. Reopen the output in Word and verify the page breaks. To work on another file, use **Open DOCX**. Example corrections never appear for personal files.

| Stage | Editable file | Evidence |
|---|---|---|
| Fictional two-page guide | [Input DOCX](examples/field-guide.docx) | [Three findings in 14 pairs](docs/output/issues.csv) |
| Layout pass | [Styled DOCX](docs/output/styled.docx) | [Word PDF with original wording](docs/output/styled.pdf) |
| Human-reviewed copy | [Reviewed DOCX](docs/output/reviewed.docx) | [Word PDF](docs/output/reviewed.pdf) and [recheck CSV](docs/output/verified.csv) |

The source and reviewed copies differ in three places. **80 mm** becomes **60 mm**, **Figure 2** becomes **Figure 1**, and `{sensor_id}` becomes `{probe_id}`. The sample tests compare text nodes and all non-body package parts. Both DOCX exports were opened in Microsoft Word and inspected as two-page documents with the figure, tables and footer intact.

## File handling

- Standard, trusted DOCX only. Imports are capped at 18 MB, 40 MB unpacked, 800 parts, 2,600 paragraphs and 160 tables. Use a copy with tracked changes resolved. Password-protected files, macros, signatures, embedded packages and some advanced structures are unsupported.
- Formatting targets body paragraphs, recognized headings, captions and top-level tables. The first table row is treated as a header. Body XML is reserialized and ZIP entries are stored without compression. A larger file is expected. Complex paragraphs are read-only for text changes.
- The checker compares consecutive English then Chinese paragraphs and the last two cells of simple rows. It compares numeric tokens, selected units and placeholders. It cannot judge translation meaning. Inspect decimal conventions, unusual units, merged cells, complex fields and page breaks manually.
- No server, analytics or remote fonts. The browser reads in memory. Original media, links and metadata can remain in the exported file. Review sensitive documents before sharing.

The [example generator](scripts/sample.py) uses Python, python-docx and Pillow. Set `SAMPLE_FONT` to a local TrueType font if Arial is unavailable.

### Build and test

The [source](src/) compiles to one standalone `index.html`. Open that file directly or run these commands with Node.js 22 or later. No npm packages are required.

```sh
node scripts/build.mjs
node scripts/build.mjs --check
npm test

# Optional end-to-end tests in a fresh Python environment
python -m pip install -r requirements-test.txt
python -m playwright install chromium firefox webkit
python tests/browser.py
```

The example passed 14 Node tests plus browser workflows in Chromium, Firefox and WebKit on Windows. See the [browser test](tests/browser.py) and [phone view](docs/mobile.png). For the deployed version, run `python tests/browser.py --url https://samuelnnorto-crypto.github.io/foliotwin-docx/`.

---

## 简体中文

[**打开在线演示**](https://samuelnnorto-crypto.github.io/foliotwin-docx/) · [英文案例单页](docs/case.pdf) · [下载离线版](https://github.com/samuelnnorto-crypto/foliotwin-docx/archive/refs/heads/main.zip) · [中文手机界面](docs/mobile.png)

英文和示意图写的是 60 毫米，中文却写成了 80 毫米。FolioTwin 把版式处理与文字修改分开。套用版式时，数字、图号和变量原样保留。

1. 在原稿和排版后预览之间切换，试用紧凑版式，单独调整标题正文、表格和题注规则。
2. 下载[只改版式的 Word](docs/output/styled.docx)。样例中的 14 组英中对照仍保留 3 处刻意设置的差异。
3. 依次检查偏移量、图号和变量名。点击“填入样例修正”，核对后“保存并复查”。自己的文件不会显示样例答案，复杂格式的段落需在 Word 中编辑。
4. 下载[校订后的 Word](docs/output/reviewed.docx) 和[复核表](docs/output/verified.csv)。网页版用于预览，最终分页请以 Word 为准。

[原始手册](examples/field-guide.docx) · [初次检查表](docs/output/issues.csv) · [保留原文的排版 PDF](docs/output/styled.pdf) · [复核后的 PDF](docs/output/reviewed.pdf)

样例中的 80 mm 更正为 60 mm，图 2 更正为图 1，`{sensor_id}` 更正为 `{probe_id}`。测试逐一核对了正文文本与其他文件部件。两个输出均用 Microsoft Word 打开并逐页检查，保留两页、插图、表格与页脚。

### 适用范围

仅打开可信的标准 DOCX。文件最大 18 MB，解压后最多 40 MB、800 个部件、2,600 个段落和 160 个表格。请先在副本上处理修订，不支持加密文件、宏、签名及部分嵌入对象。格式调整针对正文、可识别的标题、图注和顶层表格，默认第一行为表头。导出时不压缩，文件可能变大。

检查相邻的先英后中段落和简单表格的末两列，比对数字、常见单位与变量。译文语义、合并单元格、复杂域和分页仍需人工检查。文件在本地处理，结果可能保留原有元数据、链接及图片。自行生成样例可使用[脚本](scripts/sample.py)，需要 python-docx 和 Pillow。

### 运行与验证

下载并解压后，直接打开 `index.html` 即可离线使用。开发时使用 Node.js 22 及以上版本，运行 `node scripts/build.mjs` 重新打包，`npm test` 运行核心测试，无需安装 npm 依赖。此版本通过了 14 项 Node 测试，并在 Windows 的 Chromium、Firefox、WebKit 中完成了[浏览器测试](tests/browser.py)。上方英文部分列出了复现命令。
