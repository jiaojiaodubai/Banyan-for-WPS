import type { CitationSource } from "../typings/style"
import type { BanyanFieldData, FieldAndData, NoteCitationFieldPair, NoteHandle } from "../utils/field"
import {
  NOTE_TYPE_ENDNOTE,
  collectAllNoteCitations,
  createEmptyRichText,
  duplicateRangeLike,
  fieldHasCodeKind,
  isBanyanFieldData,
  isUnknownRecord,
  noteTypeFromStoryType,
  readFieldData,
} from "../utils/field"
import { logWarn } from "../utils/log"
import { useI10n } from "../utils/i10n"
import { getPreference } from "./preference"
import type { PrefStyle } from "./preference"

const CHAPTER_BREAK_MESSAGE_ZH = {
  chapterBreak: " ==========Banyan章节分隔符（请勿编辑）========== ",
  notInMainText: "章节分隔符只能插入在主文档正文中。",
  notAtParagraphStart: "章节分隔符只能插入在段落开头。",
  inField: "章节分隔符不能插入在域代码中，请将光标移到普通正文位置。",
  noStyle: "请先在设置中选择引用样式。",
}

const CHAPTER_BREAK_MESSAGE_EN = {
  chapterBreak: " ==========Banyan chapter break (Do not edit)========== ",
  notInMainText: "Chapter breaks can only be inserted into the main text of the document.",
  notAtParagraphStart: "Chapter breaks can only be inserted at the beginning of a paragraph.",
  inField: "Chapter breaks cannot be inserted inside fields. Move the cursor to normal text.",
  noStyle: "Please set citation style in Preferences first.",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { chapterBreak: CHAPTER_BREAK_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { chapterBreak: CHAPTER_BREAK_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { chapterBreak: CHAPTER_BREAK_MESSAGE_EN },
})

export type ChapterBreak = BanyanFieldData & {
  type: "chapter-break";
  style: PrefStyle;
  bibliographyTitleStyle: string;
  bibliographyEntryStyle: string;
  extraSource?: CitationSource;
}

export function isChapterBreak(v: unknown): v is ChapterBreak {
  return (
    isBanyanFieldData(v) &&
    v.type === "chapter-break" &&
    "style" in v &&
    isPrefStyle(v.style) &&
    (!("extraSource" in v) || isCitationSource(v.extraSource))
  )
}

export function isCitationSource(v: unknown): v is CitationSource {
  return (
    isUnknownRecord(v) &&
    Array.isArray(v.cites) &&
    isUnknownRecord(v.params)
  )
}

function isPrefStyle(v: unknown): v is PrefStyle {
  const props = [
    "id",
    "title",
    "citationType",
  ]
  return (
    isUnknownRecord(v) &&
    props.every((prop) => typeof v[prop] === "string") &&
    (v.options === undefined || isUnknownRecord(v.options))
  )
}

export async function onInsertChapterBreakEvent(): Promise<void> {
  if (wps.Selection.StoryType !== wps.Enum.wdMainTextStory) {
    alert(t("chapterBreak.notInMainText"))
    return
  }
  if (wps.Selection.Range.Fields.Count > 0) {
    alert(t("chapterBreak.inField"))
    return
  }
  if (!isSelectionAtParagraphStart(wps.Selection.Range)) {
    alert(t("chapterBreak.notAtParagraphStart"))
    return
  }
  const pref = await getPreference()
  if (!pref) {
    alert(t("chapterBreak.noStyle"))
    return
  }
  insertChapterBreak(pref.style, pref.bibliographyTitleStyle, pref.bibliographyEntryStyle, pref.extraSource)
}

export function canInsertChapterBreakAtSelection(): boolean {
  if (wps.Selection.StoryType !== wps.Enum.wdMainTextStory) {
    return false
  }
  if (wps.Selection.Range.Fields.Count > 0) {
    return false
  }
  return isSelectionAtParagraphStart(wps.Selection.Range)
}

export function insertChapterBreak(style: PrefStyle, bibliographyTitleStyle: string, bibliographyEntryStyle: string, extraSource?: CitationSource) {
  const selection = ensureCaretInMainText()
  const breakData: ChapterBreak = {
    type: "chapter-break",
    style,
    bibliographyTitleStyle,
    bibliographyEntryStyle,
    extraSource,
    // 考虑不用 Field.Result 来显示提示文本，而是直接放在域代码里
    // 这样提示文本可以在“切换域代码”时显示或隐藏，既能提醒用户又不至于引入字符影响排版细节
    content: createEmptyRichText(),
  }
  const field = selection.Fields.Add(
    selection.Range,
    wps.Enum.wdFieldAddin,
    // 从 API 传入参数，以便获得带有 `ADDIN` 前缀的域代码，这样才能读取 Data 属性
    t("chapterBreak.chapterBreak"),
  )
  field.Data = JSON.stringify(breakData)
  // 默认显示 Code 中的提示文本
  field.ShowCodes = true
  field.Locked = true
  // 突出显示，方便用户识别和删除
  field.Code.Font.Color = wps.Enum.wdColorRed
  field.Result.InsertParagraphAfter()
  // 自动换行：将光标移到分隔符后的新段落，跳过刚插入的段落标记
  const caret = field.Result.Duplicate
  caret.SetRange(field.Result.End + 1, field.Result.End + 1)
  caret.Select()
}

function isSelectionAtParagraphStart(range: Wps.Range): boolean {
  const caret = range.Duplicate
  caret.Collapse(wps.Enum.wdCollapseStart)
  if (caret.Paragraphs.Count === 0) {
    return false
  }
  const paragraphStart = caret.Paragraphs.Item(1).Range.Start
  return caret.Start === paragraphStart
}

export function findPreviousChapterBreak(): FieldAndData<ChapterBreak> | null {
  const originalRange = wps.Selection.Range.Duplicate
  try {
    const selection = ensureCaretInMainText()
    let field = selection.PreviousField()
    while (field !== null) {
      // 先按域代码分类（章节分隔符的域代码就是提示文本），命中后才读数据。
      if (fieldHasCodeKind(field, "chapter")) {
        const data = readFieldData<ChapterBreak>(field)
        if (isChapterBreak(data)) {
          return {
            field,
            data,
          }
        }
      }
      field = field.Previous
    }
    return null
  }
  finally {
    originalRange.Select()
  }
}

export function findNextChapterBreak(): FieldAndData<ChapterBreak> | null {
  const originalRange = wps.Selection.Range.Duplicate
  try {
    const selection = ensureCaretInMainText()
    let field = selection.NextField()
    while (field !== null) {
      if (fieldHasCodeKind(field, "chapter")) {
        const data = readFieldData<ChapterBreak>(field)
        if (isChapterBreak(data)) {
          return {
            field,
            data,
          }
        }
      }
      field = field.Next
    }
    return null
  }
  finally {
    originalRange.Select()
  }
}

export function ensureCaretInMainText() {
  // 确保在主文档正文中：若在注释 story 里，先按注释引用标记映射回正文（注释正文
  // 没有自己的章节范围，按页码回跳会落到错误位置）；映射失败才退回当前页末尾。
  if (wps.Selection.StoryType !== wps.Enum.wdMainTextStory) {
    const referenceStart = noteReferenceStartAtSelection()
    if (referenceStart !== null) {
      const caret = wps.ActiveDocument.Content.Duplicate
      caret.SetRange(referenceStart, referenceStart)
      caret.Select()
    }
    else {
      const currentPage = wps.Selection.Information(
        wps.Enum.wdActiveEndPageNumber,
      )
      const pageRange = wps.Selection.GoTo(wps.Enum.wdGoToPage, wps.Enum.wdGoToAbsolute, currentPage)
      pageRange.Collapse(wps.Enum.wdCollapseEnd)
      pageRange.Select()
    }
  }
  if (wps.Selection.Fields.Count > 0) {
    const field = wps.Selection.Fields.Item(1)
    if (fieldHasCodeKind(field, "chapter")) {
      const after = field.Result.Duplicate
      after.Collapse(wps.Enum.wdCollapseEnd)
      after.Select()
      return wps.Selection
    }
  }
  const selection = wps.Selection
  selection.Collapse(wps.Enum.wdCollapseEnd)
  return selection
}

export function getUpdateRange(): Wps.Range {
  const prevChapterBreak = findPreviousChapterBreak()
  // 范围起点：上一个分章符的开头（定义本章），或文档开头（第一章）
  const start = prevChapterBreak
    ? prevChapterBreak.field.Result.Start
    : wps.ActiveDocument.Content.Start
  const nextChapterBreak = findNextChapterBreak()
  // 范围终点：下一个分章符的开头，或文档结尾
  const end = nextChapterBreak
    ? nextChapterBreak.field.Result.Start
    : wps.ActiveDocument.Content.End
  const range = wps.ActiveDocument.Content.Duplicate
  range.SetRange(start, end)
  return range
}

// --- 注释 story 与位置版范围（对应 VBA 的 modChapterBreak 位置版 API） ---

export type ChapterBreakBounds = {
  prevStart: number
  nextStart: number
  hasPrev: boolean
  hasNext: boolean
  found: boolean
}

/**
 * 位置版 GetUpdateRange：返回 `position` 前后的 ChapterBreak 边界，**不移动选区**。
 * 文档里完全没有 ChapterBreak 时 `found = false`，调用方据此报错而不是猜范围
 * （对应 VBA 的 GetChapterBreakBoundsAtPosition）。
 */
export function getChapterBreakBoundsAtPosition(position: number): ChapterBreakBounds {
  const content = wps.ActiveDocument.Content
  const result: ChapterBreakBounds = {
    prevStart: content.Start,
    nextStart: content.End,
    hasPrev: false,
    hasNext: false,
    found: false,
  }

  try {
    const fields = content.Fields
    const count = fields.Count
    for (let i = 1; i <= count; i += 1) {
      const field = fields.Item(i)
      if (field.Type !== wps.Enum.wdFieldAddin) continue
      if (!fieldHasCodeKind(field, "chapter")) continue

      result.found = true
      // 章节分隔符的域起点 = 域代码起点前一个字符（域起始标记），与 getUpdateRange 一致。
      const breakStart = field.Code.Start - 1
      if (breakStart < position) {
        if (!result.hasPrev || breakStart > result.prevStart) {
          result.prevStart = breakStart
          result.hasPrev = true
        }
      }
      else if (!result.hasNext || breakStart < result.nextStart) {
        result.nextStart = breakStart
        result.hasNext = true
      }
    }
  }
  catch (error) {
    logWarn("ChapterBreak", "Failed to scan chapter break bounds at position.", error)
  }
  return result
}

/**
 * 位置版章节范围；文档没有 ChapterBreak 时返回 null。
 *
 * 尾注书目的 strict 范围规则要求明确的 ChapterBreak，不能静默回退整篇文档。
 */
export function getUpdateRangeAtPosition(position: number): Wps.Range | null {
  const bounds = getChapterBreakBoundsAtPosition(position)
  if (!bounds.found) return null
  const end = bounds.nextStart < bounds.prevStart ? bounds.prevStart : bounds.nextStart
  return duplicateRangeLike(wps.ActiveDocument.Content, bounds.prevStart, end)
}

/** 光标在注释 story 里时，返回该注释引用标记在正文中的位置；否则 null。 */
export function noteReferenceStartAtSelection(): number | null {
  const noteType = noteTypeFromStoryType(wps.Selection.StoryType)
  if (!noteType) return null

  const caret = wps.Selection.Range.End
  const collection = noteType === NOTE_TYPE_ENDNOTE
    ? wps.ActiveDocument.Endnotes
    : wps.ActiveDocument.Footnotes
  try {
    const count = collection.Count
    for (let i = 1; i <= count; i += 1) {
      const note = collection.Item(i) as NoteHandle
      const range = note.Range
      if (range.Start <= caret && range.End >= caret) {
        return note.Reference.Start
      }
    }
  }
  catch (error) {
    logWarn("ChapterBreak", "Failed to locate the note at the caret.", error)
  }
  return null
}

/**
 * 选区版章节范围（对应 VBA 的 GetUpdateRangeForSelection）：
 * 主正文用普通章节范围；在注释 story 里先映射到引用标记，再按位置取章节范围，
 * 没有 ChapterBreak 时退化为整篇文档（与 in-text 路径一致）。
 */
export function getUpdateRangeForSelection(): Wps.Range | null {
  if (wps.Selection.StoryType === wps.Enum.wdMainTextStory) {
    return getUpdateRange()
  }
  const referenceStart = noteReferenceStartAtSelection()
  if (referenceStart === null) return null
  return getUpdateRangeAtPosition(referenceStart) ?? wps.ActiveDocument.Content.Duplicate
}

/**
 * 主正文书目（分节尾注模式）覆盖的尾注范围（对应 VBA 的 FieldNoteBibliographyScope）。
 *
 * 判定顺序：
 * 1. 读取 `[插入点, 文档末尾)` 的 `Range.Endnotes.Count`（宿主原生 range-scoped 计数）；
 * 2. 为 0：插入点之后没有尾注，用户意图必然是“前面的尾注”，ChapterBreak 可省略，
 *    用普通章节范围（无 ChapterBreak 时整篇文档）—— relaxed；
 * 3. 大于 0：前后归属不明确，必须由 ChapterBreak 严格定界；定界范围内含 Banyan
 *    尾注引注的 Word section 必须恰好一个，否则报 noChapterBreak / ambiguousSections /
 *    noCitations，不猜。
 */
export type NoteBibliographyScopeStatus = "ok" | "noCitations" | "noChapterBreak" | "ambiguousSections"

export type NoteBibliographyScope = {
  status: NoteBibliographyScopeStatus
  chapterRange: Wps.Range | null
  sectionRange: Wps.Range | null
  sectionIndex: number
  notePairs: NoteCitationFieldPair[]
  strict: boolean
  sectionCount?: number
}

export function getNoteBibliographyScope(anchorPosition: number): NoteBibliographyScope {
  const empty: NoteBibliographyScope = {
    status: "noChapterBreak",
    chapterRange: null,
    sectionRange: null,
    sectionIndex: 0,
    notePairs: [],
    strict: false,
  }

  const content = wps.ActiveDocument.Content
  // 分节尾注书目的范围只由尾注定义：同一章里的脚注既不强制 strict，也不进书目。
  let endnotePairs: NoteCitationFieldPair[] = []
  try {
    endnotePairs = collectAllNoteCitations().filter((pair) => pair.kind === NOTE_TYPE_ENDNOTE)
  }
  catch (error) {
    logWarn("ChapterBreak", "Failed to collect note citations for bibliography scope.", error)
    return empty
  }

  const anchorSection = sectionAtPosition(anchorPosition)

  let endnotesAfter = 0
  let headEndnotes = 0
  try {
    endnotesAfter = duplicateRangeLike(content, anchorPosition, content.End).Endnotes.Count
  }
  catch (error) {
    logWarn("ChapterBreak", "Failed to read endnote count after the insertion point.", error)
    return empty
  }

  if (endnotesAfter > 0) {
    try {
      headEndnotes = duplicateRangeLike(content, content.Start, anchorPosition).Endnotes.Count
    }
    catch {
      headEndnotes = 0
    }
    if (headEndnotes === 0) {
      // 插入点前后都没有尾注：确定性的“范围内无引注”非法情况。
      return { ...empty, status: "noCitations" }
    }
  }
  else {
    // relaxed：ChapterBreak 可省略，落到普通章节范围（无 ChapterBreak 时整篇文档）。
    const relaxedRange = getUpdateRangeAtPosition(anchorPosition) ?? content.Duplicate
    const relaxedPairs = filterPairsInRange(endnotePairs, relaxedRange)
    if (relaxedPairs.length === 0) {
      return { ...empty, status: "noCitations", chapterRange: relaxedRange }
    }
    return {
      status: "ok",
      chapterRange: relaxedRange,
      sectionRange: anchorSection ? anchorSection.Range.Duplicate : null,
      sectionIndex: anchorSection ? anchorSection.Index : 0,
      notePairs: relaxedPairs,
      strict: false,
    }
  }

  // strict：必须有 ChapterBreak，且范围内只有一个含尾注引注的 Word section。
  const bounds = getChapterBreakBoundsAtPosition(anchorPosition)
  if (!bounds.found) {
    return empty
  }
  const chapterEnd = bounds.nextStart < bounds.prevStart ? bounds.prevStart : bounds.nextStart
  const chapterRange = duplicateRangeLike(content, bounds.prevStart, chapterEnd)

  const pairsBySection = new Map<number, NoteCitationFieldPair[]>()
  for (const pair of endnotePairs) {
    let referenceStart = 0
    try {
      referenceStart = pair.note.Reference.Start
    }
    catch {
      continue
    }
    if (referenceStart < chapterRange.Start || referenceStart >= chapterRange.End) continue
    const section = sectionAtPosition(referenceStart)
    const sectionIndex = section ? section.Index : 0
    const bucket = pairsBySection.get(sectionIndex) ?? []
    bucket.push(pair)
    pairsBySection.set(sectionIndex, bucket)
  }

  if (pairsBySection.size === 0) {
    return { ...empty, status: "noCitations", chapterRange }
  }
  if (pairsBySection.size > 1) {
    return { ...empty, status: "ambiguousSections", chapterRange, sectionCount: pairsBySection.size }
  }

  const [onlyIndex, onlyPairs] = [...pairsBySection.entries()][0]
  const onlySection = sectionByIndex(onlyIndex)
  const sectionStart = Math.max(chapterRange.Start, onlySection ? onlySection.Range.Start : chapterRange.Start)
  const sectionEnd = Math.min(chapterRange.End, onlySection ? onlySection.Range.End : chapterRange.End)
  const sectionRange = duplicateRangeLike(content, sectionStart, Math.max(sectionStart, sectionEnd))
  return {
    status: "ok",
    chapterRange,
    sectionRange,
    sectionIndex: onlyIndex,
    notePairs: onlyPairs,
    strict: true,
  }
}

function filterPairsInRange(pairs: NoteCitationFieldPair[], range: Wps.Range): NoteCitationFieldPair[] {
  return pairs.filter((pair) => {
    try {
      const referenceStart = pair.note.Reference.Start
      return referenceStart >= range.Start && referenceStart < range.End
    }
    catch {
      return false
    }
  })
}

function sectionAtPosition(position: number): Wps.Section | null {
  try {
    const sections = wps.ActiveDocument.Sections
    const count = sections.Count
    for (let i = 1; i <= count; i += 1) {
      const section = sections.Item(i)
      const range = section.Range
      if (position >= range.Start && position < range.End) return section
    }
  }
  catch (error) {
    logWarn("ChapterBreak", "Failed to resolve the section at a position.", error)
  }
  return null
}

function sectionByIndex(index: number): Wps.Section | null {
  if (index < 1) return null
  try {
    return wps.ActiveDocument.Sections.Item(index)
  }
  catch {
    return null
  }
}
