/**
 * 尾注场景矩阵：脚注 / 分节末尾尾注 / 文档末尾尾注，以及它们之间的转换。
 *
 * 覆盖需求中的“Bibliography 在注释前 / 注释后”与 WPS 自带转换后的清理矩阵。
 * `/refresh` 用页面内 fetch mock 返回确定数据，避免依赖 Zotero 后端与模态弹窗；
 * 转换、书目插入、刷新全部走生产函数。
 */

import type { Preference } from "../src/modules/preference"
import { NOTE_TYPE_ENDNOTE, NOTE_TYPE_FOOTNOTE } from "../src/utils/field"
import {
  collectAllNoteCitations,
  collectBibliographyFieldsInNoteStory,
  collectNoteCitationsInRange,
  createNoteCitationAtRange,
} from "../src/utils/field"
import {
  collectBibliographyFieldsInRange,
  onBibliographyEvent,
} from "../src/modules/bibliography"
import { getNoteBibliographyScope } from "../src/modules/chapter-break"
import { savePreference } from "../src/modules/preference"
import { refreshAll } from "../src/modules/refresh"
import { assert, type TestContext } from "./framework"
import { getDocumentEnd, makeNoteCitation, resetTestDocument } from "./fixtures"

const MODULE = "endnote-scenario"
const NOTE_STYLE = {
  id: "scenario-note-style",
  title: "Scenario Note Style",
  citationType: "note-citation" as const,
  options: {},
}
const TITLE_STYLE = "Banyan Scenario Bibliography Title"
const ENTRY_STYLE = "Banyan Scenario Bibliography Entry"
const BIB_TITLE_ID = "scenario-bib-title"
const BIB_ENTRY_ID = "scenario-bib-entry-1"

type NoteKind = "footnote" | "endnote"

function referenceFor(id: string): string {
  return id.endsWith("-2") ? "2" : "1"
}

function makePreference(noteType: "footnote" | "endnote"): Preference {
  return {
    syncItems: false,
    refreshAll: true,
    noteType,
    style: NOTE_STYLE,
    bibliographyTitleStyle: TITLE_STYLE,
    bibliographyEntryStyle: ENTRY_STYLE,
  }
}

/** 安装 mock 后端：/refresh 回显确定引注 + 两条书目行。 */
function installMockRefresh(): () => void {
  const originalFetch = window.fetch
  const mocked: typeof fetch = async (input, init) => {
    const url = typeof input === "string"
      ? input
      : input instanceof URL ? input.toString() : input.url
    if (!url.includes("/banyan/refresh")) {
      return originalFetch(input as never, init as never)
    }
    let contexts: { id: string, cites?: unknown[], params?: unknown, noteType?: string }[] = []
    try {
      const body = JSON.parse(String(init?.body ?? "{}")) as { contexts?: typeof contexts }
      contexts = Array.isArray(body.contexts) ? body.contexts : []
    }
    catch {
      contexts = []
    }
    const data = {
      citations: contexts.map((context) => ({
        id: context.id,
        type: context.noteType ? "note-citation" : "intext-citation",
        source: {
          cites: Array.isArray(context.cites) ? context.cites : [],
          params: context.params ?? {},
        },
        content: { text: `MOCKED ${context.id}`, marks: [] },
        reference: { text: referenceFor(context.id), marks: [] },
      })),
      bibliography: [
        {
          id: BIB_TITLE_ID,
          type: "bibliography-title",
          content: { text: "参考文献", marks: [] },
        },
        {
          id: BIB_ENTRY_ID,
          type: "bibliography-entry",
          content: { text: "[1] Scenario entry.", marks: [] },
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

function selectCollapsed(position: number): Wps.Range {
  const range = wps.ActiveDocument.Content.Duplicate
  range.SetRange(position, position)
  range.Select()
  return range
}

function selectDocumentEnd(): void {
  const range = wps.ActiveDocument.Content.Duplicate
  range.Collapse(wps.Enum.wdCollapseEnd)
  range.Select()
}

function selectNoteEnd(note: Wps.Footnote | Wps.Endnote): void {
  const range = note.Range.Duplicate
  range.Collapse(wps.Enum.wdCollapseEnd)
  range.Select()
}

function insertChapterBreakFieldAt(position: number, style = NOTE_STYLE): Wps.Field {
  const range = wps.ActiveDocument.Content.Duplicate
  range.SetRange(position, position)
  const field = range.Fields.Add(
    range,
    wps.Enum.wdFieldAddin,
    " ==========Banyan chapter break (Do not edit)========== ",
    false,
  )
  field.Data = JSON.stringify({
    type: "chapter-break",
    style,
    bibliographyTitleStyle: TITLE_STYLE,
    bibliographyEntryStyle: ENTRY_STYLE,
    content: { text: "", marks: [] },
  })
  return field
}

function insertSectionBreakAtDocumentEnd(): void {
  const document = wps.ActiveDocument
  const range = document.Content.Duplicate
  range.SetRange(document.Content.End - 1, document.Content.End - 1)
  range.InsertBreak(wps.Enum.wdSectionBreakNextPage)
}

function findParagraphStart(text: string): number {
  const paragraphs = wps.ActiveDocument.Paragraphs
  for (let i = 1; i <= paragraphs.Count; i += 1) {
    const paragraph = paragraphs.Item(i)
    if (String(paragraph.Range.Text ?? "").includes(text)) {
      return paragraph.Range.Start
    }
  }
  throw new Error(`paragraph not found: ${text}`)
}

/** 在章节分隔符之前找一个空段落，返回它的起点（用于“注释后”的书目块）。 */
function findEmptyParagraphBefore(position: number): number {
  const paragraphs = wps.ActiveDocument.Paragraphs
  let found = -1
  for (let i = 1; i <= paragraphs.Count; i += 1) {
    const paragraph = paragraphs.Item(i)
    const start = paragraph.Range.Start
    if (start >= position) break
    if (String(paragraph.Range.Text ?? "") === "\r" && start > found) {
      found = start
    }
  }
  if (found < 0) throw new Error("empty paragraph before chapter break not found")
  return found
}

function createNote(id: string, kind: NoteKind): Wps.Field {
  const data = makeNoteCitation(id)
  // 与 mock 后端使用同一套稳定编号，避免刷新时无谓地触发 note 重建。
  data.reference = { text: referenceFor(id), marks: [] }
  const created = createNoteCitationAtRange(getDocumentEnd(), data, kind)
  return created.field
}

function mainBibliographyFields(): Wps.Field[] {
  return collectBibliographyFieldsInRange(wps.ActiveDocument.Content)
}

function assertMainBibliographyGreaterThan(minimum: number, label: string): void {
  const count = mainBibliographyFields().length
  assert.ok(count >= minimum, `${label}: expected >= ${minimum} main-text bibliography fields, got ${count}`)
}

function assertNoNoteStoryBibliography(label: string): void {
  assert.equal(collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length, 0, `${label}: endnote-story residual`)
  assert.equal(collectBibliographyFieldsInNoteStory(NOTE_TYPE_FOOTNOTE).length, 0, `${label}: footnote-story residual`)
}

export async function runEndnoteScenarioTests(context: TestContext): Promise<void> {
  // 1. 分节末尾尾注：Bibliography 在注释前（正文块位于本节正文末尾，尾部已无尾注）。
  await context.test(MODULE, "section-end bibliography before notes", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      await savePreference(makePreference("endnote"))
      createNote("scenario-sec-before-1", "endnote")
      createNote("scenario-sec-before-2", "endnote")

      selectDocumentEnd()
      await onBibliographyEvent()

      assertMainBibliographyGreaterThan(2, "section-end before")
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_ENDNOTE)
      assertNoNoteStoryBibliography("section-end before")
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 2. 分节末尾尾注：Bibliography 在注释后（下一节主正文、章节分隔符之前 → strict scope）。
  await context.test(MODULE, "section-end bibliography after notes", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      await savePreference(makePreference("endnote"))

      document.Content.Text = "FIRST SECTION BODY. "
      insertChapterBreakFieldAt(document.Content.Start)
      createNote("scenario-sec-after-1", "endnote")
      insertSectionBreakAtDocumentEnd()
      selectDocumentEnd()
      const caret = wps.Selection.Range.Duplicate
      caret.InsertAfter("\rSECOND SECTION BODY. ")
      createNote("scenario-sec-after-2", "endnote")

      const secondBodyStart = findParagraphStart("SECOND SECTION BODY.")
      const chapterBreak = insertChapterBreakFieldAt(secondBodyStart)
      const emptyBefore = findEmptyParagraphBefore(chapterBreak.Code.Start - 1)
      const anchor = selectCollapsed(emptyBefore)
      const scope = getNoteBibliographyScope(anchor.Start)
      assert.equal(scope.status, "ok")
      assert.equal(scope.strict, true)
      assert.equal(scope.notePairs.length, 1)
      assert.equal(scope.notePairs[0].id, "scenario-sec-after-1")

      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "section-end after")
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assertNoNoteStoryBibliography("section-end after")
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 3. 文档末尾尾注：Bibliography 在注释后（尾注区全局块）。
  await context.test(MODULE, "document-end bibliography after notes", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await savePreference(makePreference("endnote"))
      createNote("scenario-doc-after-1", "endnote")
      createNote("scenario-doc-after-2", "endnote")

      const notes = document.Endnotes
      selectNoteEnd(notes.Item(notes.Count))
      await onBibliographyEvent()

      assert.ok(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length >= 2,
        "document-end after: expected a global bibliography in the endnote story",
      )
      assert.equal(mainBibliographyFields().length, 0)
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 3b. 文档末尾尾注：Bibliography 在注释前（直接在主正文末尾插入，用户位置自由）。
  await context.test(MODULE, "document-end bibliography before notes", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await savePreference(makePreference("endnote"))
      createNote("scenario-doc-before-1", "endnote")
      createNote("scenario-doc-before-2", "endnote")

      selectDocumentEnd()
      await onBibliographyEvent()

      assertMainBibliographyGreaterThan(2, "document-end before")
      assert.equal(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length,
        0,
        "document-end before: should not create an endnote-area block",
      )
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_ENDNOTE)
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })
  // 4. 文档末尾尾注：Bibliography 在注释前（转换残留），插入尾注区全局块后被互斥删除。
  await context.test(MODULE, "document-end keeps main-text residue until endnote block replaces it", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      await savePreference(makePreference("footnote"))
      createNote("scenario-residue-1", "footnote")
      createNote("scenario-residue-2", "footnote")
      selectDocumentEnd()
      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "residue footnote before conversion")

      // 脚注 → 文档末尾尾注：主正文书目成为“注释前”的残留。
      document.Footnotes.Convert()
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await refreshAll()

      assertMainBibliographyGreaterThan(2, "document-end residue after refresh")
      assertNoNoteStoryBibliography("document-end residue after refresh")
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_ENDNOTE)

      // 用户在尾注区插入全局块：主正文残留被删除（互斥）。
      const notes = document.Endnotes
      selectNoteEnd(notes.Item(notes.Count))
      await onBibliographyEvent()
      assert.ok(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length >= 2,
        "document-end residue: endnote-area block was not inserted",
      )
      assert.equal(mainBibliographyFields().length, 0, "document-end residue: main-text block should be removed")
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 5. 脚注 → 分节末尾尾注：保留主正文 Bibliography。
  await context.test(MODULE, "footnote to section-end keeps main-text bibliography", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      await savePreference(makePreference("footnote"))
      createNote("scenario-fn-to-sec-1", "footnote")
      createNote("scenario-fn-to-sec-2", "footnote")
      selectDocumentEnd()
      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "footnote to section-end before conversion")

      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      document.Footnotes.Convert()
      await refreshAll()

      assertMainBibliographyGreaterThan(2, "footnote to section-end after conversion")
      assertNoNoteStoryBibliography("footnote to section-end")
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_ENDNOTE)
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 6. 分节末尾尾注 → 脚注：保留主正文 Bibliography，刷新脚注路径。
  await context.test(MODULE, "section-end to footnote keeps main-text bibliography", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      await savePreference(makePreference("endnote"))
      createNote("scenario-sec-to-fn-1", "endnote")
      createNote("scenario-sec-to-fn-2", "endnote")
      selectDocumentEnd()
      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "section-end to footnote before conversion")

      document.Endnotes.Convert()
      await refreshAll()

      assertMainBibliographyGreaterThan(2, "section-end to footnote after conversion")
      assertNoNoteStoryBibliography("section-end to footnote")
      assert.equal(collectNoteCitationsInRange(document.Content).length, 2)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_FOOTNOTE)
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 7. 分节末尾尾注 → 文档末尾尾注（改 EndnoteOptions.Location）：主正文块成为残留并保留。
  await context.test(MODULE, "section-end to document-end keeps main-text residue", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      await savePreference(makePreference("endnote"))
      createNote("scenario-sec-to-doc-1", "endnote")
      createNote("scenario-sec-to-doc-2", "endnote")
      selectDocumentEnd()
      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "section-end to document-end before switch")

      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await refreshAll()

      assertMainBibliographyGreaterThan(2, "section-end to document-end residue after refresh")
      assertNoNoteStoryBibliography("section-end to document-end")
      assert.equal(collectAllNoteCitations().length, 2)
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 8. 文档末尾尾注 → 分节末尾尾注（改 Location）：全局块仍有效；主正文块插入后才互斥删除。
  await context.test(MODULE, "document-end to section-end keeps global block until main-text replaces it", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await savePreference(makePreference("endnote"))
      createNote("scenario-doc-to-sec-1", "endnote")
      createNote("scenario-doc-to-sec-2", "endnote")
      const notes = document.Endnotes
      selectNoteEnd(notes.Item(notes.Count))
      await onBibliographyEvent()
      assert.ok(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length >= 2,
        "document-end to section-end: endnote-area block missing before switch",
      )

      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      await refreshAll()

      // 尾注区仍有全局块时按 global mode 刷新；切到分节末尾后该块仍是合法的全局书目。
      assert.ok(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length >= 2,
        "document-end to section-end: global block should remain valid after the location switch",
      )
      assert.equal(mainBibliographyFields().length, 0)
      assert.equal(collectAllNoteCitations().length, 2)

      // 在分节末尾模式下插入主正文块：删除尾注区全局块（互斥）。
      selectDocumentEnd()
      await onBibliographyEvent()
      assertMainBibliographyGreaterThan(2, "section-end after global block")
      assert.equal(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length,
        0,
        "section-end main-text block should replace the endnote-area global block",
      )
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  // 9. 文档末尾尾注 → 脚注：被拖进最后一个脚注的书目在刷新时删除。
  await context.test(MODULE, "document-end to footnote removes note-story bibliography", async () => {
    const document = wps.ActiveDocument
    let originalLocation: number | null = null
    const restore = installMockRefresh()
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      await savePreference(makePreference("endnote"))
      createNote("scenario-doc-to-fn-1", "endnote")
      const notes = document.Endnotes
      selectNoteEnd(notes.Item(notes.Count))
      await onBibliographyEvent()
      assert.ok(collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length >= 2)

      document.Endnotes.Convert()
      await refreshAll()

      assert.equal(collectNoteCitationsInRange(document.Content).length, 1)
      assert.equal(collectNoteCitationsInRange(document.Content)[0].kind, NOTE_TYPE_FOOTNOTE)
      assert.equal(
        collectBibliographyFieldsInNoteStory(NOTE_TYPE_FOOTNOTE).length,
        0,
        "document-end to footnote: footnote-area bibliography should be removed",
      )
    }
    finally {
      restore()
      try {
        if (originalLocation !== null) document.Content.EndnoteOptions.Location = originalLocation
      }
      finally {
        resetTestDocument()
      }
    }
  })

  resetTestDocument()
}
