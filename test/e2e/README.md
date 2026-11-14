# 尾注端到端结构验证（.docx 拆包）

在真实 WPS 中构造尾注场景并保存为 `.docx`，再拆包检查 OOXML，确认：

- 尾注引用（`w:endnoteReference`）与尾注 story（`word/endnotes.xml`）的归属；
- Banyan 域（`BANYAN_CITATION` / `BANYAN_BIBLIOGRAPHY`）所在的 part 与顺序；
- 文档级尾注位置（`w:endnotePr/w:pos`，缺省即 `docEnd`）；
- 参考文献表块的位置与段落样式（`文献列表标题` / `文献列表题录`）；
- 脚注↔尾注转换后的书目清理（注释区不得残留书目域）。

直接看 `.docx` 内部结构比看 PDF 更可靠：PDF 只保留外观，无法区分“尾注引用”“自定义标记文本”“普通正文”。

## 前置条件

1. 本仓库 dev server：`npm run dev`（端口 3889）。
2. WPS 加载项页面已接入调试桥（`npx wps-bridge status` 能看到页面；没有时 `--launch` 会启动 WPS）。
3. Zotero 数据目录下已安装至少一个 `note-citation` 样式。可将
   `banyan-styles/site/dist/styles/<id>/style.js` 复制为
   `<Zotero 数据目录>/banyan/<id>.js`，重启 Zotero 后生效。默认使用
   `gb-t-7714-2005-note`，不存在时会退回 `chicago-18-notes`。
4. 不需要 Banyan 后端：`build-docs.ts` 用页面内 `fetch` mock 提供确定的 `/refresh` 响应，
   避免离线弹窗阻塞页面。

## 运行

```powershell
# 1) 构造文档并保存（--launch 仅在 WPS 未接入时使用）
npx wps-bridge run ./test/e2e/build-docs.ts --launch --timeout 600000

# 2) 拆包分析（默认目录 %TEMP%\banyan-e2e\docx）
pwsh -NoProfile -ExecutionPolicy Bypass -File .\test\e2e\inspect-docx.ps1
```

产物：

- `%TEMP%\banyan-e2e\docx\section-end.docx`、`document-end.docx`、`document-end-before.docx`、
  `footnote-to-endnote.docx`、`endnote-to-footnote.docx`
- 同目录 `inspect-report.json`（每个文档的结构化摘要）
- 退出码 0 表示全部断言通过。

## 场景与检查点

| 场景 | 构造 | 结构断言 |
| --- | --- | --- |
| `section-end` | 两节；每节末尾尾注；两个 ChapterBreak；每节一个主正文书目块 | `w:endnotePr/w:pos=sectEnd`；2 个正文 `w:endnoteReference`；2 个 `BANYAN_CITATION` 在 `endnotes.xml`；4 个 `BANYAN_BIBLIOGRAPHY` 在 `document.xml` 且**位于分节符之后**；`endnotes.xml` 中无书目域 |
| `document-end` | 文档末尾尾注 + 尾注区全局书目 | `w:endnotePr/w:pos` 缺省（= `docEnd`）；2 个正文尾注引用；书目域在 `endnotes.xml`，并入最后一个尾注；正文无书目域 |
| `document-end-before` | 文档末尾尾注 + 主正文书目（注释前） | `w:pos` 缺省（= `docEnd`）；2 个正文尾注引用；书目域在 `document.xml`；`endnotes.xml` 无书目域 |
| `footnote-to-endnote` | 脚注引注 + 主正文书目 → `Footnotes.Convert()` → 生产 `refreshAll()` | 2 个正文尾注引用；2 个 `BANYAN_CITATION` 在 `endnotes.xml`；主正文书目保留；`endnotes.xml`/`footnotes.xml` 均无书目域 |
| `endnote-to-footnote` | 尾注引注 + 尾注区书目 → `Endnotes.Convert()` → 生产 `refreshAll()` | 1 个正文脚注引用；1 个 `BANYAN_CITATION` 在 `footnotes.xml`；`footnotes.xml` 无书目残留 |

## WPS 实测注意点

- `Document.SaveAs2` 和 `FileSystem.mkdirSync` 在 Windows 上要求**反斜杠**路径，正斜杠会静默失败；
  `mkdirSync` 只创建单级目录，嵌套目录要逐级创建。
- WPS 把文档级尾注位置写在 `word/settings.xml` 的 `w:endnotePr`，而不是 `w:sectPr`；
  默认 `docEnd` 时省略 `w:pos`。
- Banyan 用自定义引用标记（reference 文本），因此注释正文开头是字面数字 + `Endnote Reference`
  字符样式，而不是 `w:endnoteRef`；这与既有脚注实现一致，编号由 Banyan 渲染数据决定。
- 尾注区全局书目块会并入最后一个尾注的 Range（与 Word 相同），因此它出现在最后一个
  `w:endnote` 内，而不是独立的 `w:endnote`。
