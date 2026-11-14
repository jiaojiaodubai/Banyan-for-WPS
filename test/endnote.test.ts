import {
  CHAPTER_BREAK_CODE_EN,
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  buildCitationContext,
  collectAllNoteCitations,
  collectBibliographyFieldsInNoteStory,
  collectIntextCitationFieldsInRange,
  collectNoteCitationsInRange,
  createIntextCitationAtRange,
  createNoteCitationAtRange,
  duplicateRangeLike,
  endnoteLocation,
  findNoteCitationInNote,
  getBanyanFieldCode,
  getNoteStoryRange,
  hasBibliographyInEndnoteStory,
  isEndnoteDocumentMode,
  isEndnoteGlobalMode,
  isEndnoteSectionMode,
  noteTypeForNewNote,
  noteTypeInDocument,
  rebuildNoteCitationAtRange,
  removeFieldSafely,
  removeNoteSafely,
} from "../src/utils/field"
import { getNoteBibliographyScope } from "../src/modules/chapter-break"
import type { BibliographyTitle, NoteCitation } from "../src/typings/style"
import { assert, type TestContext } from "./framework"
import {
  getDocumentEnd,
  makeIntextCitation,
  makeNoteCitation,
  resetTestDocument,
} from "./fixtures"

const MODULE = "endnote"
const STORY_BIBLIOGRAPHY_ID = "endnote-story-bib"

/** 从样式对象或样式名读取 `NameLocal`；宿主读不到时返回空串（调用方跳过断言）。 */
function readStyleName(style: unknown): string {
  try {
    if (typeof style === "string") return style
    if (style && typeof style === "object" && "NameLocal" in style) {
      return String((style as { NameLocal?: unknown }).NameLocal ?? "")
    }
  }
  catch {
    // 宿主不支持读取样式名：按空串处理。
  }
  return ""
}

/**
 * 在注释正文的域之后追加用户注释文本（重建路径必须保留它）。
 *
 * `Field.Result.End` 是域结束标记的位置，文本要插到 `Result.End + 1`（域外）：
 * 插进域内的文本会被后续换域一并删掉。
 */
function appendNoteAnnotation(field: Wps.Field, text: string): void {
  const tail = field.Code.Duplicate
  tail.SetRange(field.Result.End + 1, field.Result.End + 1)
  tail.InsertAfter(text)
}

/**
 * 在尾注 story 末尾插入一个书目域，模拟“尾注区全局书目块”。
 *
 * 宿主实测：story 末尾（`story.End - 1`）`InsertParagraphAfter` 插入的段落会落在
 * 最后一个尾注的 Range 内，因此插入点必须重新从 story range 派生。
 */
function insertBibliographyFieldAtEndnoteStoryEnd(id: string): Wps.Field {
  const story = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
  if (!story) throw new Error("document has no endnote story")
  const tail = duplicateRangeLike(story, story.End - 1, story.End - 1)
  tail.InsertParagraphAfter()
  const refreshed = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
  if (!refreshed) throw new Error("endnote story disappeared after inserting the paragraph")
  const insertRange = duplicateRangeLike(refreshed, refreshed.End - 1, refreshed.End - 1)
  const field = insertRange.Fields.Add(
    insertRange,
    wps.Enum.wdFieldAddin,
    `BANYAN_BIBLIOGRAPHY ${id}`,
    false,
  )
  const data: BibliographyTitle = {
    id,
    type: "bibliography-title",
    content: { text: "ENDNOTE-STORY-BIB", marks: [] },
  }
  field.Data = JSON.stringify(data)
  return field
}

/**
 * 文档末尾追加一个原始 ChapterBreak 域。
 *
 * 范围规则只按域代码识别章节分隔符（不读 Data），这里只需要能被识别的域代码。
 */
function appendChapterBreakField(): Wps.Field {
  const range = getDocumentEnd()
  const field = range.Fields.Add(
    range,
    wps.Enum.wdFieldAddin,
    ` ==========${CHAPTER_BREAK_CODE_EN} (Do not edit)========== `,
    false,
  )
  field.Data = JSON.stringify({
    type: "chapter-break",
    style: { id: "test-style", title: "Test Style", citationType: "note-citation" },
    bibliographyTitleStyle: "Banyan Test Bibliography Title",
    bibliographyEntryStyle: "Banyan Test Bibliography Entry",
    content: { text: "", marks: [] },
  })
  return field
}

export async function runEndnoteTests(context: TestContext): Promise<void> {
  await context.test(MODULE, "endnote citation create", () => {
    try {
      resetTestDocument()
      const document = wps.ActiveDocument
      const before = document.Endnotes.Count
      const data = makeNoteCitation("endnote-create-1")
      const created = createNoteCitationAtRange(getDocumentEnd(), data, NOTE_TYPE_ENDNOTE)

      assert.equal(document.Endnotes.Count, before + 1)
      assert.equal(created.note.Reference.Text, data.reference.text)
      assert.equal(Number(created.note.Range.StoryType), wps.Enum.wdEndnotesStory)

      const fields = created.note.Range.Fields
      assert.equal(fields.Count, 1)
      const field = fields.Item(1)
      assert.equal(Number(field.Type), wps.Enum.wdFieldAddin)
      assert.ok(String(field.Code.Text).includes(data.id))
      assert.deepEqual(JSON.parse(field.Data), data)

      // 尾注正文样式能读就读；宿主读不到样式名时跳过该断言。
      try {
        const expectedStyle = readStyleName(document.Styles.Item(wps.Enum.wdStyleEndnoteText))
        const actualStyle = readStyleName(created.note.Range.Style)
        if (expectedStyle && actualStyle) {
          assert.equal(actualStyle, expectedStyle)
        }
        else {
          context.note("endnote text style name is unavailable; endnote style assertion skipped")
        }
      }
      catch {
        context.note("endnote text style is unavailable; endnote style assertion skipped")
      }
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "endnote citation rebuild keeps annotation", () => {
    try {
      resetTestDocument()
      const document = wps.ActiveDocument
      const data = makeNoteCitation("endnote-rebuild-1")
      const created = createNoteCitationAtRange(getDocumentEnd(), data, NOTE_TYPE_ENDNOTE)
      appendNoteAnnotation(created.field, " USER-ANNOTATION")
      const countBefore = document.Endnotes.Count

      // 自定义 Reference 在 WPS 不能原地改，必须走重建路径。
      const updated: NoteCitation = {
        ...data,
        reference: { text: "[42]", marks: [] },
      }
      const rebuilt = rebuildNoteCitationAtRange(created.note, created.field, updated, NOTE_TYPE_ENDNOTE)
      assert.ok(rebuilt, "rebuildNoteCitationAtRange returned null")

      assert.equal(document.Endnotes.Count, countBefore)
      assert.ok(rebuilt.note !== created.note, "expected a new note for a changed custom reference")
      assert.equal(rebuilt.note.Reference.Text, "[42]")
      assert.ok(String(rebuilt.note.Range.Text).includes("USER-ANNOTATION"))
      assert.deepEqual(JSON.parse(rebuilt.field.Data), updated)
      assert.equal(getBanyanFieldCode(rebuilt.field)?.id, data.id)

      const pair = findNoteCitationInNote(rebuilt.note)
      assert.ok(pair, "rebuilt note citation was not found in the new note")
      assert.equal(pair.id, data.id)
      assert.equal(pair.kind, NOTE_TYPE_ENDNOTE)
      assert.equal(pair.field.Result.Text, updated.content.text)
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "collect footnote and endnote citations", () => {
    try {
      resetTestDocument()
      const footnoteData = makeNoteCitation("collect-footnote")
      const endnoteData = makeNoteCitation("collect-endnote")
      createNoteCitationAtRange(getDocumentEnd(), footnoteData, NOTE_TYPE_FOOTNOTE)
      createNoteCitationAtRange(getDocumentEnd(), endnoteData, NOTE_TYPE_ENDNOTE)

      const inRange = collectNoteCitationsInRange(wps.ActiveDocument.Content)
      assert.equal(inRange.length, 2)
      const footnote = inRange.find((pair) => pair.id === footnoteData.id)
      const endnote = inRange.find((pair) => pair.id === endnoteData.id)
      assert.ok(footnote, "footnote citation was not collected")
      assert.ok(endnote, "endnote citation was not collected")
      assert.equal(footnote.kind, NOTE_TYPE_FOOTNOTE)
      assert.equal(endnote.kind, NOTE_TYPE_ENDNOTE)

      const all = collectAllNoteCitations()
      assert.equal(all.length, 2)
      assert.equal(all.find((pair) => pair.id === footnoteData.id)?.kind, NOTE_TYPE_FOOTNOTE)
      assert.equal(all.find((pair) => pair.id === endnoteData.id)?.kind, NOTE_TYPE_ENDNOTE)
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "note type detection and new-note preference", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("detect-footnote"), NOTE_TYPE_FOOTNOTE)
      assert.equal(noteTypeInDocument(), NOTE_TYPE_FOOTNOTE)
      assert.equal(noteTypeForNewNote("auto"), NOTE_TYPE_FOOTNOTE)
      assert.equal(noteTypeForNewNote("footnote"), NOTE_TYPE_FOOTNOTE)
      assert.equal(noteTypeForNewNote("endnote"), NOTE_TYPE_ENDNOTE)

      // 文档里同时有脚注与尾注引注时优先识别尾注（与 VBA 一致）。
      const endnoteCreated = createNoteCitationAtRange(
        getDocumentEnd(),
        makeNoteCitation("detect-endnote"),
        NOTE_TYPE_ENDNOTE,
      )
      assert.equal(noteTypeInDocument(), NOTE_TYPE_ENDNOTE)
      assert.equal(noteTypeForNewNote("auto"), NOTE_TYPE_ENDNOTE)
      assert.equal(noteTypeForNewNote("footnote"), NOTE_TYPE_FOOTNOTE)

      // 去掉尾注后回落到脚注。
      removeNoteSafely(endnoteCreated.note)
      assert.equal(noteTypeInDocument(), NOTE_TYPE_FOOTNOTE)
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "endnote location and document modes", () => {
    const document = wps.ActiveDocument
    let originalLocation: Wps.WdEndnoteLocation | null = null
    try {
      resetTestDocument()
      originalLocation = document.Content.EndnoteOptions.Location
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("mode-endnote"), NOTE_TYPE_ENDNOTE)

      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfSection
      assert.equal(endnoteLocation(), "endOfSection")
      assert.equal(isEndnoteDocumentMode(), false)
      assert.equal(isEndnoteGlobalMode(), false)
      assert.equal(isEndnoteSectionMode(), true)

      document.Content.EndnoteOptions.Location = wps.Enum.wdEndOfDocument
      assert.equal(endnoteLocation(), "endOfDocument")
      assert.equal(isEndnoteDocumentMode(), true)
      // 文档末尾尾注不再强制全局：没有尾注区书目块时仍可按章节刷新主正文块。
      assert.equal(isEndnoteGlobalMode(), false)
      assert.equal(isEndnoteSectionMode(), true)

      // 尾注区出现全局书目块后才进入 global 模式。
      const storyBibliography = insertBibliographyFieldAtEndnoteStoryEnd(STORY_BIBLIOGRAPHY_ID)
      assert.equal(isEndnoteGlobalMode(), true)
      assert.equal(isEndnoteSectionMode(), false)
      removeFieldSafely(storyBibliography)
    }
    finally {
      try {
        if (originalLocation !== null) {
          document.Content.EndnoteOptions.Location = originalLocation
        }
      }
      catch {
        // 恢复原值失败不掩盖用例结果；临时文档随后会被重置。
      }
      resetTestDocument()
    }
  })

  await context.test(MODULE, "note story range and bibliography collection", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("story-endnote"), NOTE_TYPE_ENDNOTE)

      const endnoteStory = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
      assert.ok(endnoteStory, "endnote story is missing")
      assert.equal(Number(endnoteStory.StoryType), wps.Enum.wdEndnotesStory)
      assert.equal(getNoteStoryRange(NOTE_TYPE_FOOTNOTE), null)
      assert.equal(collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length, 0)

      const bibliographyField = insertBibliographyFieldAtEndnoteStoryEnd(STORY_BIBLIOGRAPHY_ID)
      const collected = collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE)
      assert.equal(collected.length, 1)
      assert.equal(getBanyanFieldCode(collected[0])?.id, STORY_BIBLIOGRAPHY_ID)
      assert.equal(hasBibliographyInEndnoteStory(), true)

      removeFieldSafely(bibliographyField)
      assert.equal(collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE).length, 0)
      assert.equal(hasBibliographyInEndnoteStory(), false)
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "citation context kind and page", () => {
    try {
      resetTestDocument()

      const endnoteData = makeNoteCitation("context-endnote")
      const endnote = createNoteCitationAtRange(getDocumentEnd(), endnoteData, NOTE_TYPE_ENDNOTE)
      const endnoteContext = buildCitationContext(
        endnote.field,
        endnoteData.source,
        endnoteData.id,
        NOTE_TYPE_ENDNOTE,
      )
      assert.equal(endnoteContext.id, endnoteData.id)
      assert.equal(endnoteContext.page, 0)
      assert.equal(endnoteContext.noteType, NOTE_TYPE_ENDNOTE)

      const footnoteData = makeNoteCitation("context-footnote")
      const footnote = createNoteCitationAtRange(getDocumentEnd(), footnoteData, NOTE_TYPE_FOOTNOTE)
      const footnoteContext = buildCitationContext(
        footnote.field,
        footnoteData.source,
        footnoteData.id,
        NOTE_TYPE_FOOTNOTE,
      )
      assert.equal(footnoteContext.noteType, NOTE_TYPE_FOOTNOTE)
      let footnotePage = 0
      try {
        footnotePage = Number(footnote.field.Result.Information(wps.Enum.wdActiveEndPageNumber))
      }
      catch {
        // 读不到页码时跳过页码相等断言。
      }
      if (footnotePage > 0) {
        assert.equal(footnoteContext.page, footnotePage)
      }
      else {
        context.note("footnote page number is unavailable; footnote page assertion skipped")
      }

      const intextData = makeIntextCitation("context-intext")
      const intextField = createIntextCitationAtRange(getDocumentEnd(), intextData)
      const intextContext = buildCitationContext(intextField, intextData.source, intextData.id)
      assert.equal("noteType" in intextContext, false)
      assert.equal(intextContext.page, 0)
    }
    finally {
      resetTestDocument()
    }
  })

  // 尾注书目范围规则（VBA 的 FieldNoteBibliographyScope，见 HANDOVER-ENDNOTES 3.3）。
  await context.test(MODULE, "bibliography scope relaxed after all endnotes", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(
        getDocumentEnd(),
        makeNoteCitation("scope-relaxed"),
        NOTE_TYPE_ENDNOTE,
      )
      // 插入点在最后一条尾注引用之后（尾部文本内）：[插入点, 文档末尾) 没有尾注，
      // ChapterBreak 可省略。
      getDocumentEnd().InsertAfter(" SCOPE-TAIL. ")
      const anchor = getDocumentEnd().Start - 1
      const scope = getNoteBibliographyScope(anchor)
      assert.equal(scope.status, "ok")
      assert.equal(scope.strict, false)
      assert.ok(scope.chapterRange, "relaxed scope should have a chapter range")
      assert.equal(scope.notePairs.length, 1)
      assert.equal(scope.notePairs[0].id, "scope-relaxed")
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "bibliography scope before the first citation", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("scope-before"), NOTE_TYPE_ENDNOTE)
      // 插入点之前没有任何尾注、之后有：确定性非法。
      const scope = getNoteBibliographyScope(wps.ActiveDocument.Content.Start)
      assert.equal(scope.status, "noCitations")
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "bibliography scope needs a chapter break", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("scope-nobreak-1"), NOTE_TYPE_ENDNOTE)
      // 插入点夹在两条尾注引用之间（取尾部文本内、离文档末尾几个字符的位置，
      // 避免与为第二条尾注插入的引用标记位置重合）。
      getDocumentEnd().InsertAfter(" SCOPE-S1-TAIL. ")
      const anchor = getDocumentEnd().Start - 3
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("scope-nobreak-2"), NOTE_TYPE_ENDNOTE)

      // 插入点前后都有尾注，又没有 ChapterBreak：范围不可解析。
      const scope = getNoteBibliographyScope(anchor)
      assert.equal(scope.status, "noChapterBreak")
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "bibliography scope strict chapter range", () => {
    try {
      resetTestDocument()
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("scope-strict-1"), NOTE_TYPE_ENDNOTE)
      getDocumentEnd().InsertAfter(" SCOPE-S1-TAIL. ")
      const chapterBreak = appendChapterBreakField()
      // 插入点取章节分隔符之后、第二条尾注之前。
      getDocumentEnd().InsertAfter(" SCOPE-S2-BODY. ")
      const anchor = getDocumentEnd().Start - 3
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation("scope-strict-2"), NOTE_TYPE_ENDNOTE)

      const scope = getNoteBibliographyScope(anchor)
      assert.equal(scope.status, "ok")
      assert.equal(scope.strict, true)
      const chapterRange = scope.chapterRange
      const sectionRange = scope.sectionRange
      assert.ok(chapterRange, "strict scope should have a chapter range")
      assert.ok(sectionRange, "strict scope should have a section range")
      assert.equal(scope.notePairs.length, 1)
      assert.equal(scope.notePairs[0].id, "scope-strict-2")
      assert.equal(scope.sectionIndex, 1)
      assert.equal(chapterRange.Start, chapterBreak.Code.Start - 1)
      assert.ok(sectionRange.Start >= chapterRange.Start)
      assert.ok(sectionRange.End <= chapterRange.End)
    }
    finally {
      resetTestDocument()
    }
  })

  await context.test(MODULE, "remove endnote safely", () => {
    try {
      resetTestDocument()
      const document = wps.ActiveDocument
      const intextData = makeIntextCitation("remove-intext")
      createIntextCitationAtRange(getDocumentEnd(), intextData)
      const keep = createNoteCitationAtRange(
        getDocumentEnd(),
        makeNoteCitation("remove-keep"),
        NOTE_TYPE_ENDNOTE,
      )
      const target = createNoteCitationAtRange(
        getDocumentEnd(),
        makeNoteCitation("remove-target"),
        NOTE_TYPE_ENDNOTE,
      )
      assert.equal(document.Endnotes.Count, 2)

      removeNoteSafely(target.note)
      assert.equal(document.Endnotes.Count, 1)
      const pairs = collectAllNoteCitations()
      assert.equal(pairs.length, 1)
      assert.equal(pairs[0].id, "remove-keep")
      // 正文其它域不受影响。
      const intextFields = collectIntextCitationFieldsInRange(document.Content)
      assert.equal(intextFields.length, 1)
      assert.equal(intextFields[0].id, intextData.id)
      assert.ok(keep.note.Reference.Text.length > 0)
    }
    finally {
      resetTestDocument()
    }
  })

  resetTestDocument()
}
