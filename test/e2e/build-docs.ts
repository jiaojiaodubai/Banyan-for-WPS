/**
 * GUI/端到端结构验证：在真实 WPS 中构造尾注文档并保存为 .docx，
 * 随后由 inspect-docx.ps1 拆包分析 OOXML，确认域、尾注引用、story 归属与书目位置。
 *
 * 运行（需要 dev server + 调试桥）：
 *   npx wps-bridge run ./test/e2e/build-docs.ts --launch --timeout 600000
 *
 * 说明：引用/书目通过生产函数创建并插入；`/refresh` 用页面内 fetch mock 提供确定数据，
 * 因此不依赖 Zotero 后端，也避免离线弹窗把页面卡住。转换后的清理走生产 refresh 流程。
 */

import {
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  createNoteCitationAtRange,
  readFieldData,
  restoreMainTextAfterNote,
} from "../../src/utils/field"
import type { NoteCitation } from "../../src/typings/style"
import {
  getNoteStoryRange,
  collectBibliographyFieldsInNoteStory,
} from "../../src/utils/field"
import { insertChapterBreak } from "../../src/modules/chapter-break"
import { onBibliographyEvent } from "../../src/modules/bibliography"
import { savePreference, type Preference } from "../../src/modules/preference"
import { refreshAll } from "../../src/modules/refresh"
import type { RichText } from "../../src/typings/unit"

type FieldInfo = { story: string, code: string, id: string, dataType: string }

type DocReport = {
  name: string
  path: string
  endnoteLocation: number | string
  endnoteReferenceCount: number
  footnoteReferenceCount: number
  fields: FieldInfo[]
  noteJson: { kind: string, reference: string, bodyText: string, noteType: string }[]
  bibliographyInEndnoteStory: number
  bibliographyInFootnoteStory: number
}

/** WPS 的 SaveAs2/mkdirSync 在 Windows 上要求反斜杠路径；正斜杠会静默失败。 */
function toWindowsPath(path: string): string {
  return path.replace(/\//g, "\\").replace(/\\+$/, "")
}

const OUTPUT_PARENT = `${toWindowsPath(wps.Env.GetTempPath())}\\banyan-e2e`
const OUTPUT_DIR = `${OUTPUT_PARENT}\\docx`

function ensureOutputDir(): void {
  // WPS 的 FileSystem.mkdirSync 是单级创建（非递归），嵌套目录要逐级建。
  const root = OUTPUT_PARENT
  for (const dir of [root, OUTPUT_DIR]) {
    try {
      if (!wps.FileSystem.existsSync(dir)) {
        wps.FileSystem.mkdirSync(dir)
      }
    }
    catch {
      // 已存在或宿主不支持时继续，SaveAs2 后再校验文件是否真的落盘。
    }
  }
}

function makeItem(key: string, title: string, lastName: string, year: string) {
  return {
    id: key,
    key,
    itemType: "journalArticle",
    uri: `http://zotero.org/users/0/items/${key}`,
    title,
    date: year,
    year,
    firstCreator: lastName,
    publicationTitle: "Journal of E2E Testing",
    volume: "3",
    issue: "2",
    pages: "11-29",
    DOI: `10.1000/${key}`,
    language: "en-US",
    creators: [{ creatorType: "author", firstName: "Ada", lastName }],
    tags: [],
    extra: {},
  }
}

function richText(text: string): RichText {
  return { text, marks: [] }
}

function makeNoteCitation(id: string, referenceText: string, itemKey: string): NoteCitation {
  const item = makeItem(itemKey, `Title of ${itemKey}`, "Lovelace", "2024")
  return {
    id,
    type: "note-citation",
    source: {
      cites: [{ item: item as never, params: {} }],
      params: {},
    },
    content: richText(`Mocked citation ${id}`),
    reference: richText(referenceText),
  }
}

/** mock `/refresh`：按请求 context 回显确定数据，避免依赖后端与 GUI。 */
function installMockRefresh(): () => void {
  const originalFetch = window.fetch
  const mocked: typeof fetch = async (input, init) => {
    const url = typeof input === "string"
      ? input
      : input instanceof URL ? input.toString() : input.url
    if (!url.includes("/banyan/refresh")) {
      return originalFetch(input as never, init as never)
    }

    let contexts: {
      id: string
      cites?: unknown[]
      params?: unknown
    }[] = []
    try {
      const body = JSON.parse(String(init?.body ?? "{}")) as {
        contexts?: typeof contexts
      }
      contexts = Array.isArray(body.contexts) ? body.contexts : []
    }
    catch {
      contexts = []
    }

    const data = {
      citations: contexts.map((context, index) => ({
        id: context.id,
        type: "note-citation",
        source: {
          cites: Array.isArray(context.cites) ? context.cites : [],
          params: context.params ?? {},
        },
        content: richText(`Mocked citation ${context.id}`),
        reference: richText(rightReferenceFor(context.id, index)),
      })),
      bibliography: [
        {
          id: "mock-bib-title",
          type: "bibliography-title",
          content: richText("参考文献"),
        },
        {
          id: "mock-bib-entry-1",
          type: "bibliography-entry",
          content: richText("[1] Mocked entry one."),
        },
      ],
    }
    return new Response(JSON.stringify({ ok: true, data }), {
      status: 200,
      headers: { "Content-Type": "application/json" },
    })
  }
  window.fetch = mocked
  return () => {
    window.fetch = originalFetch
  }
}

function rightReferenceFor(id: string, index: number): string {
  if (id === "e2e-note-a") return "1"
  if (id === "e2e-note-b") return "2"
  return String(index + 1)
}

async function buildPreference(noteType: "footnote" | "endnote"): Promise<Preference> {
  // 直接用已安装的 note-citation 样式构造偏好，不弹样式对话框。
  const noteStyle = {
    id: "gb-t-7714-2005-note",
    title: "GB/T 7714-2005 (Footnote)",
    citationType: "note-citation" as const,
    options: {},
  }
  const pref: Preference = {
    syncItems: false,
    refreshAll: true,
    noteType,
    style: noteStyle,
    bibliographyTitleStyle: "文献列表标题",
    bibliographyEntryStyle: "文献列表题录",
  }
  await savePreference(pref)
  return pref
}

function selectCollapsed(position: number): Wps.Range {
  const range = wps.ActiveDocument.Content.Duplicate
  range.SetRange(position, position)
  range.Select()
  return range
}

function selectEndOfContent(): void {
  const range = wps.ActiveDocument.Content.Duplicate
  range.Collapse(wps.Enum.wdCollapseEnd)
  range.Select()
}

function paragraphStartContaining(needle: string): number {
  const paragraphs = wps.ActiveDocument.Paragraphs
  for (let i = 1; i <= paragraphs.Count; i += 1) {
    const paragraph = paragraphs.Item(i)
    if (String(paragraph.Range.Text ?? "").includes(needle)) {
      return paragraph.Range.Start
    }
  }
  throw new Error(`paragraph not found: ${needle}`)
}

function insertNoteAtContentEnd(id: string, referenceText: string, noteType: "footnote" | "endnote"): Wps.Field {
  const range = wps.ActiveDocument.Content.Duplicate
  range.Collapse(wps.Enum.wdCollapseEnd)
  const data = makeNoteCitation(id, referenceText, id)
  const created = createNoteCitationAtRange(range, data, noteType)
  restoreMainTextAfterNote(created.note)
  return created.field
}

function insertSectionBreakAtContentEnd(): void {
  const range = wps.ActiveDocument.Content.Duplicate
  range.SetRange(wps.ActiveDocument.Content.End - 1, wps.ActiveDocument.Content.End - 1)
  range.InsertBreak(wps.Enum.wdSectionBreakNextPage)
}

function collectStoryFields(document: Wps.Document): FieldInfo[] {
  const result: FieldInfo[] = []
  const push = (story: string, fields: Wps.Fields) => {
    for (let i = 1; i <= fields.Count; i += 1) {
      const field = fields.Item(i)
      const code = String(field.Code.Text ?? "")
      if (!/BANYAN_/i.test(code)) continue
      const data = readFieldData(field)
      result.push({
        story,
        code: code.trim(),
        id: (data as { id?: string } | null)?.id ?? "",
        dataType: (data as { type?: string } | null)?.type ?? "",
      })
    }
  }
  try {
    push("main", document.Fields)
  }
  catch {
    // 主正文域读取失败时继续收集注释 story。
  }
  const endnoteStory = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
  if (endnoteStory) {
    try {
      push("endnote", endnoteStory.Fields)
    }
    catch {
      // 忽略。
    }
  }
  const footnoteStory = getNoteStoryRange(NOTE_TYPE_FOOTNOTE)
  if (footnoteStory) {
    try {
      push("footnote", footnoteStory.Fields)
    }
    catch {
      // 忽略。
    }
  }
  return result
}

function describeDoc(name: string, path: string, document: Wps.Document): DocReport {
  let endnoteLocation: number | string = "n/a"
  try {
    endnoteLocation = document.Content.EndnoteOptions.Location
  }
  catch (error) {
    endnoteLocation = String(error)
  }

  let endnoteReferenceCount = 0
  let footnoteReferenceCount = 0
  try {
    const content = document.Content
    endnoteReferenceCount = content.Endnotes.Count
    footnoteReferenceCount = content.Footnotes.Count
  }
  catch {
    // 旧宿主无尾注集合。
  }

  const noteJson: DocReport["noteJson"] = []
  const collectNotes = (collection: Wps.Endnotes | Wps.Footnotes, kind: string) => {
    for (let i = 1; i <= collection.Count; i += 1) {
      const note = collection.Item(i) as Wps.Footnote | Wps.Endnote
      let fieldText = ""
      try {
        const fields = note.Range.Fields
        for (let j = 1; j <= fields.Count; j += 1) {
          const code = String(fields.Item(j).Code.Text ?? "")
          if (/BANYAN_CITATION/i.test(code)) {
            fieldText = readFieldData<NoteCitation>(fields.Item(j))?.id ?? ""
            break
          }
        }
      }
      catch {
        // 忽略。
      }
      noteJson.push({
        kind,
        reference: String(note.Reference.Text ?? ""),
        bodyText: String(note.Range.Text ?? "").slice(0, 80),
        noteType: fieldText,
      })
    }
  }
  try {
    collectNotes(document.Endnotes, "endnote")
  }
  catch {
    // 无尾注集合。
  }
  try {
    collectNotes(document.Footnotes, "footnote")
  }
  catch {
    // 无脚注集合。
  }

  return {
    name,
    path,
    endnoteLocation,
    endnoteReferenceCount,
    footnoteReferenceCount,
    fields: collectStoryFields(document),
    noteJson,
    bibliographyInEndnoteStory: collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length,
    bibliographyInFootnoteStory: collectBibliographyFieldsInNoteStory(NOTE_TYPE_FOOTNOTE).length,
  }
}

async function withDocument(name: string, build: (document: Wps.Document) => Promise<void>): Promise<DocReport> {
  ensureOutputDir()
  const document = Application.Documents.Add()
  const path = `${OUTPUT_DIR}\\${name}.docx`
  try {
    document.Activate()
    try {
      Application.ScreenUpdating = false
    }
    catch {
      // 宿主可能禁止。
    }
    await build(document)
    const report = describeDoc(name, path, document)
    try {
      Application.DisplayAlerts = 0
    }
    catch {
      // 忽略。
    }
    document.SaveAs2(path, wps.Enum.wdFormatXMLDocument)
    if (!wps.FileSystem.existsSync(path)) {
      throw new Error(`SaveAs2 did not produce ${path}`)
    }
    return report
  }
  finally {
    try {
      document.Close(wps.Enum.wdDoNotSaveChanges)
    }
    catch {
      // 忽略。
    }
    try {
      Application.ScreenUpdating = true
      Application.DisplayAlerts = -1
    }
    catch {
      // 忽略。
    }
  }
}

/** 场景 1：分节尾注（每节末尾）+ 主正文书目（两节）。 */
async function scenarioSectionEnd(): Promise<DocReport> {
  return withDocument("section-end", async (document) => {
    const pref = await buildPreference("endnote")
    document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
    document.Content.Text = "Section one body. "

    // 第一章分隔符
    selectCollapsed(document.Content.Start)
    insertChapterBreak(pref.style, pref.bibliographyTitleStyle, pref.bibliographyEntryStyle)

    // 第一节正文里的尾注引注
    insertNoteAtContentEnd("e2e-note-a", "1", "endnote")

    // 插入分节符，进入第二节
    insertSectionBreakAtContentEnd()
    selectEndOfContent()
    const caret = wps.Selection.Range.Duplicate
    caret.InsertAfter("\rSection two body. ")
    insertNoteAtContentEnd("e2e-note-b", "2", "endnote")

    // 第二节开头插入第二个章节分隔符（用于第一节书目的 strict 范围）
    selectCollapsed(paragraphStartContaining("Section two body."))
    insertChapterBreak(pref.style, pref.bibliographyTitleStyle, pref.bibliographyEntryStyle)

    // 第一节书目：放在第二节正文之前、第二个章节分隔符之前的空段落里
    const cb2 = document.Content.Fields
    let cb2Start = -1
    for (let i = 1; i <= cb2.Count; i += 1) {
      const field = cb2.Item(i)
      if (/Banyan章节分隔符|Banyan chapter break/i.test(String(field.Code.Text ?? ""))) {
        cb2Start = field.Code.Start - 1
      }
    }
    if (cb2Start < 0) throw new Error("second chapter break not found")
    // 在第二个章节分隔符前插入空段落作为书目块位置
    const empty = document.Content.Duplicate
    empty.SetRange(cb2Start - 1, cb2Start - 1)
    empty.InsertParagraphAfter()
    // 重新定位（插入后位置可能变化）：空段落起点 = 原 cb2Start - 1
    selectCollapsed(cb2Start - 1)
    await onBibliographyEvent()

    // 第二节书目：文档末尾（relaxed 范围）。书目块需要独立段落，先补一个空段落。
    const blockStart = wps.ActiveDocument.Content.End
    const tailCaret = wps.ActiveDocument.Content.Duplicate
    tailCaret.SetRange(blockStart, blockStart)
    tailCaret.InsertAfter("\r")
    selectCollapsed(blockStart)
    await onBibliographyEvent()
  })
}

/** 场景 2：文档末尾尾注 + 尾注区全局书目。 */
async function scenarioDocumentEnd(): Promise<DocReport> {
  return withDocument("document-end", async (document) => {
    await buildPreference("endnote")
    document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
    document.Content.Text = "Document end body. "
    insertNoteAtContentEnd("e2e-note-a", "1", "endnote")
    selectEndOfContent()
    const caret = wps.Selection.Range.Duplicate
    caret.InsertAfter("More body. ")
    insertNoteAtContentEnd("e2e-note-b", "2", "endnote")

    // 把光标放进最后一个尾注末尾，插入尾注区全局书目
    const notes = document.Endnotes
    const last = notes.Item(notes.Count)
    const bodyRange = last.Range.Duplicate
    bodyRange.Collapse(wps.Enum.wdCollapseEnd)
    bodyRange.Select()
    await onBibliographyEvent()
  })
}

/** 场景 2b：文档末尾尾注 + 主正文书目（注释前）。 */
async function scenarioDocumentEndBefore(): Promise<DocReport> {
  return withDocument("document-end-before", async (document) => {
    await buildPreference("endnote")
    document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
    document.Content.Text = "Document end before body. "
    insertNoteAtContentEnd("e2e-note-a", "1", "endnote")
    selectEndOfContent()
    const caret = wps.Selection.Range.Duplicate
    caret.InsertAfter("More before body. ")
    insertNoteAtContentEnd("e2e-note-b", "2", "endnote")

    // 独立空段落，避免书目块并入正文段落。
    const blockStart = wps.ActiveDocument.Content.End
    const tail = wps.ActiveDocument.Content.Duplicate
    tail.SetRange(blockStart, blockStart)
    tail.InsertAfter("\r")
    selectCollapsed(blockStart)
    await onBibliographyEvent()
  })
}
/** 场景 3：脚注→尾注转换后的清理（保留主正文书目）。 */
async function scenarioFootnoteToEndnote(): Promise<DocReport> {
  return withDocument("footnote-to-endnote", async (document) => {
    const pref = await buildPreference("footnote")
    document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
    document.Content.Text = "Footnote document body. "
    insertNoteAtContentEnd("e2e-note-a", "1", "footnote")
    selectEndOfContent()
    const caret = wps.Selection.Range.Duplicate
    caret.InsertAfter("Second paragraph. ")
    insertNoteAtContentEnd("e2e-note-b", "2", "footnote")

    // 主正文书目：补一个独立空段落，避免书目块并入正文段落
    const bibStart = wps.ActiveDocument.Content.End
    const bibCaret = wps.ActiveDocument.Content.Duplicate
    bibCaret.SetRange(bibStart, bibStart)
    bibCaret.InsertAfter("\r")
    selectCollapsed(bibStart)
    await onBibliographyEvent()
    if (collectBibliographyFieldsInNoteStory(NOTE_TYPE_FOOTNOTE).length === 0
      && document.Content.Fields.Count === 0) {
      throw new Error("footnote bibliography was not inserted")
    }

    // WPS 自带转换：脚注 → 尾注
    document.Footnotes.Convert()
    // 转换后走真实 refresh 流程（fetch mock），清理非法注释区书目
    await refreshAll()
    // 记录偏好与实际种类一致（模拟用户把 noteType 设为 endnote）
    pref.noteType = "endnote"
    await savePreference(pref)
  })
}

/** 场景 4：尾注→脚注转换后的清理（删除脚注区书目）。 */
async function scenarioEndnoteToFootnote(): Promise<DocReport> {
  return withDocument("endnote-to-footnote", async (document) => {
    const pref = await buildPreference("endnote")
    document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
    document.Content.Text = "Endnote document body. "
    insertNoteAtContentEnd("e2e-note-a", "1", "endnote")
    selectEndOfContent()

    // 尾注区全局书目
    const notes = document.Endnotes
    const last = notes.Item(notes.Count)
    const bodyRange = last.Range.Duplicate
    bodyRange.Collapse(wps.Enum.wdCollapseEnd)
    bodyRange.Select()
    await onBibliographyEvent()

    // WPS 自带转换：尾注 → 脚注
    document.Endnotes.Convert()
    await refreshAll()
    pref.noteType = "footnote"
    await savePreference(pref)
  })
}

export default async function buildE2eDocs(): Promise<DocReport[]> {
  ensureOutputDir()
  const restoreFetch = installMockRefresh()
  const reports: DocReport[] = []
  try {
    for (const build of [scenarioSectionEnd, scenarioDocumentEnd, scenarioDocumentEndBefore, scenarioFootnoteToEndnote, scenarioEndnoteToFootnote]) {
      const report = await build()
      reports.push(report)
      console.info(`[E2E] ${report.name} endnoteLocation=${report.endnoteLocation} fields=${report.fields.length} bibEndnoteStory=${report.bibliographyInEndnoteStory}`)
    }
  }
  finally {
    restoreFetch()
  }
  console.info(`[E2E-JSON] ${JSON.stringify(reports)}`)
  return reports
}
