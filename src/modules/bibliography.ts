import { describeRequestError, getDocumentId, isRequestError, request } from "../utils/http"
import { withPreservedDecisions } from "../utils/decisions"
import { useI10n } from "../utils/i10n"
import { withProgress } from "../utils/progress"
import { withBatchUpdate } from "../utils/batch-update"
import {
  FIELD_PLACEHOLDER_COLOR,
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  addBookmarkToField,
  applyStyleToField,
  asStyleIdentifier,
  bibliographyFieldCode,
  buildCitationContext,
  collectAllNoteCitations,
  collectBibliographyFieldsInNoteStory,
  collectIntextCitationFieldsInRange,
  collectNoteCitationsInRange,
  duplicateRangeLike,
  fieldContentEquals,
  fieldHasCodeKind,
  getBanyanFieldCode,
  getBibliographyBookmarkName,
  getBibliographyLineId,
  getNoteStoryRange,
  getWholeFieldRange,
  isBibliographyEntry,
  isBibliographyTitle,
  isEndnoteGlobalMode,
  isIntextCitation,
  isNoteCitation,
  noteTypeFromStoryType,
  noteTypeInDocument,
  readFieldData,
  readFieldDataWithText,
  removeFieldSafely,
  renderStyledFieldWithData,
} from "../utils/field"
import type {
  HostCitationContext,
  NoteCitationFieldPair,
  NoteType,
} from "../utils/field"
import type { BibliographyLine, BibliographyTitle, IntextCitation, NoteCitation } from "../typings/style"
import type { Preference } from "./preference"
import { getDocumentPreference, getPreference, asStyleBinding, savePreference } from "./preference"
import type { NoteBibliographyScope } from "./chapter-break"
import { getNoteBibliographyScope, getUpdateRange, getUpdateRangeForSelection } from "./chapter-break"
import { logError, logWarn } from "../utils/log"

const BIBLIOGRAPHY_MESSAGE_ZH = {
  wrongStory: "参考文献表只能插入正文，或（尾注文档）尾注区域中。",
  insertInEndnoteArea:
    "本文档的尾注位于文档末尾。请把光标放在最后一个尾注之后（尾注区域），再插入参考文献表。",
  multipleFields: "检测到多个域，请只选择一个书目条目域或将光标放在要插入书目的位置。",
  notBanyanBibliographyEntry: "请选择 Banyan 创建的书目条目域。",
  noStyle: "请先在设置中选择引用样式。",
  noCitationInRange: "当前章节没有检测到引注，请先添加引注。",
  scopeUnknown: "无法解析参考文献表的收集范围。",
  scopeNoChapterBreak:
    "请先插入 Banyan 章节分隔符：小节末尾尾注的参考文献范围由章节分隔符界定。",
  scopeAmbiguousSections:
    "当前章节范围内有 {count} 个 Word 小节包含尾注引注。请在小节边界插入 Banyan 章节分隔符后再插入。",
  endnoteStoryMissing: "文档没有尾注区域，无法在尾注之后插入参考文献表。",
  refreshFailed: "获取参考文献表数据失败。",
  bibliographyFailed: "编辑参考文献条目失败。",
  invalidBibliographyLine: "服务器返回的书目数据无效。",
  error: "操作参考文献表时发生错误：{message}",
  progressReason: "正在处理参考文献表...",
  styleProgressReason: "正在应用书目样式...",
}

const BIBLIOGRAPHY_MESSAGE_EN = {
  wrongStory:
    "A bibliography can only be inserted in the main text or, for endnotes, in the endnote area.",
  insertInEndnoteArea:
    "This document's endnotes are at the end of the document. Place the cursor after the last endnote (in the endnote area) and insert the bibliography there.",
  multipleFields:
    "Multiple fields detected. Select only one bibliography entry field or place the cursor where you want to insert bibliography.",
  notBanyanBibliographyEntry: "Please select a Banyan created bibliography entry field.",
  noStyle: "Please set citation style in Preferences first.",
  noCitationInRange: "No citation was found in the current section. Please add citations first.",
  scopeUnknown: "Could not resolve the bibliography scope.",
  scopeNoChapterBreak:
    "Insert a Banyan chapter break first: the endnote bibliography scope is delimited by chapter breaks.",
  scopeAmbiguousSections:
    "This chapter range contains {count} Word sections with endnote citations. Insert a Banyan chapter break at the section boundary and try again.",
  endnoteStoryMissing: "The document has no endnote area to insert the bibliography into.",
  refreshFailed: "Failed to fetch bibliography data.",
  bibliographyFailed: "Failed to edit bibliography entry.",
  invalidBibliographyLine: "Invalid bibliography data returned by server.",
  error: "An error occurred while handling bibliography: {message}",
  progressReason: "Processing bibliography...",
  styleProgressReason: "Applying bibliography styles...",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: {
    bibliography: BIBLIOGRAPHY_MESSAGE_ZH,
  },
  [wps.Enum.msoLanguageIDChineseSingapore]: {
    bibliography: BIBLIOGRAPHY_MESSAGE_ZH,
  },
  [wps.Enum.msoLanguageIDEnglishUS]: {
    bibliography: BIBLIOGRAPHY_MESSAGE_EN,
  },
})

type ActionMode =
  | { type: "add"; range: Wps.Range }
  | { type: "edit"; field: Wps.Field }

function createPendingBibliographyLine(): BibliographyTitle {
  const text = "{ BIBLIOGRAPHY }"
  return {
    id: crypto.randomUUID(),
    type: "bibliography-title",
    content: {
      text,
      marks: [
        {
          type: "color",
          start: 0,
          end: text.length,
          value: FIELD_PLACEHOLDER_COLOR,
        },
      ],
    },
  }
}

export async function onBibliographyEvent(): Promise<void> {
  try {
    const mode = getActionMode()
    if (!mode) {
      return
    }
    if (mode.type === "edit") {
      await editBibliographyEntry(mode.field)
      return
    }
    await addBibliography(mode.range)
  }
  catch (error) {
    if (isRequestError(error)) {
      // 409（另一次刷新还没结束）等 HTTP 错误要显示后端错误码对应的可读提示，
      // 不能落进通用网络错误。
      alert(describeRequestError(error))
      logError("Bibliography", "Bibliography request failed.", error.detail)
      return
    }
    logError("Bibliography", "Failed to handle bibliography event.", error)
    alert(t("bibliography.error", { message: getErrorMessage(error) }))
  }
}

function getErrorMessage(error: unknown): string {
  if (error instanceof Error) {
    return error.message
  }
  return String(error)
}

/**
 * 编辑一条已有书目题录。尾注区（全局块）属于文档级书目：该处条目的偏好取
 * 全局文档偏好，不带章节覆盖。
 */
async function editBibliographyEntry(field: Wps.Field): Promise<void> {
  const inEndnoteStory = field.Result.StoryType === wps.Enum.wdEndnotesStory
  const pref = inEndnoteStory ? getDocumentPreference() : await getPreference()
  if (!pref) {
    alert(t("bibliography.noStyle"))
    return
  }
  const style = pref.style
  const currentLine = readFieldData(field)
  if (!isBibliographyEntry(currentLine)) {
    alert(t("bibliography.notBanyanBibliographyEntry"))
    return
  }
  const response = await request("bibliography", {
    documentId: getDocumentId(),
    style: asStyleIdentifier(style),
    line: currentLine,
    extraSource: pref.extraSource,
  })
  if (!response) {
    // 用户取消：静默返回（FEATURES “用户取消 → 静默返回”）。
    return
  }
  if (!isBibliographyEntry(response.line)) {
    alert(t("bibliography.invalidBibliographyLine"))
    return
  }
  const contentChanged = !fieldContentEquals(currentLine, response.line)
  field.Data = JSON.stringify(response.line)
  if (contentChanged) {
    renderStyledFieldWithData(
      field,
      (target) => applyStyleToField(target, pref.bibliographyEntryStyle, "paragraph"),
      response.line,
      response.line.content,
    )
  }
  addBookmarkToField(field, getBibliographyBookmarkName(response.line.id))
  await savePreference({
    ...pref,
    // 条目编辑只更新 source 的引用信息：保留宿主私有 decisions。
    extraSource: response.extraSource
      ? withPreservedDecisions(response.extraSource, pref.extraSource)
      : undefined,
  })
}

/**
 * 插入书目（主文档 story）。
 *
 * story 策略（对应 VBA BibliographyAction）：
 * - 脚注 story：永远拒绝；
 * - 尾注 story：文档级“尾注之后”的全局书目；
 * - 主正文：脚注 / in-text 模式按章节范围收集；分节末尾尾注模式按 strict
 *   ChapterBreak 范围收集；文档末尾尾注模式拒绝（应插到尾注区）。
 */
async function addBibliography(insertRange: Wps.Range): Promise<void> {
  const storyType = wps.Selection.StoryType
  const inEndnoteStory = storyType === wps.Enum.wdEndnotesStory
  if (!inEndnoteStory && storyType !== wps.Enum.wdMainTextStory) {
    // 脚注 story 与页眉/页脚/文本框等其它 story 都不能插入书目。
    alert(t("bibliography.wrongStory"))
    return
  }

  const isEndnote = noteTypeInDocument() === NOTE_TYPE_ENDNOTE
  if (inEndnoteStory) {
    if (!isEndnote) {
      alert(t("bibliography.wrongStory"))
      return
    }
    await addEndnoteGlobalBibliography()
    return
  }


  const pref = await getPreference()
  if (!pref) {
    alert(t("bibliography.noStyle"))
    return
  }

  let updateRange: Wps.Range
  let contexts: HostCitationContext[]
  if (isEndnote) {
    // 分节末尾尾注：strict ChapterBreak 规则决定这个主正文块覆盖哪个 Word 小节。
    const scope = getNoteBibliographyScope(insertRange.Start)
    if (scope.status !== "ok" || !scope.chapterRange) {
      alert(getScopeErrorMessage(scope))
      return
    }
    updateRange = scope.chapterRange
    contexts = collectScopeCitationContexts(scope)
  }
  else {
    updateRange = getUpdateRange()
    contexts = collectCitationContexts(updateRange)
  }

  if (contexts.length === 0) {
    alert(t("bibliography.noCitationInRange"))
    return
  }

  await withProgress(
    t("bibliography.progressReason"),
    () => addBibliographyBlock(insertRange, updateRange, contexts, pref),
  )
}

function getScopeErrorMessage(scope: NoteBibliographyScope): string {
  switch (scope.status) {
    case "noChapterBreak":
      return t("bibliography.scopeNoChapterBreak")
    case "ambiguousSections":
      return t("bibliography.scopeAmbiguousSections", { count: scope.sectionCount ?? 0 })
    case "noCitations":
      return t("bibliography.noCitationInRange")
    default:
      return t("bibliography.scopeUnknown")
  }
}

/**
 * 主正文书目插入：先建占位域给出视觉反馈，请求成功后删除范围内的旧书目并插入新块。
 *
 * 与 VBA 一致：插入是“删旧块 + 写新块”，不做单块 diff —— 范围里可能同时存在多个
 * 块或用户内容，按单块索引删改会把块间内容一起删掉。
 */
async function addBibliographyBlock(
  insertRange: Wps.Range,
  updateRange: Wps.Range,
  contexts: HostCitationContext[],
  pref: Preference,
): Promise<void> {
  let pendingField: Wps.Field | null = createPendingBibliographyField(insertRange, pref)
  try {
    const response = await request("refresh", {
      documentId: getDocumentId(),
      style: asStyleBinding(pref.style),
      contexts,
      syncItems: pref.syncItems,
    })
    if (!response) {
      // 用户取消：静默移除占位域并返回，不当作错误。
      removeFieldSafely(pendingField)
      pendingField = null
      return
    }
    const lines = response.bibliography.filter((line) =>
      isBibliographyTitle(line) || isBibliographyEntry(line),
    )
    if (lines.length === 0) {
      removeFieldSafely(pendingField)
      pendingField = null
      alert(t("bibliography.invalidBibliographyLine"))
      return
    }
    // 占位域先移除：它可能离旧书目块很远，留着会让“首域到末域”的一次性删除
    // 跨越两者之间的用户内容。
    removeFieldSafely(pendingField)
    pendingField = null
    // 旧块删除后 `insertRange`（live range）仍指向用户要插入的位置。
    deleteExistingBibliography(updateRange)
    insertBibliography(insertRange, lines, pref)
    // 主正文块生效即切换为“章节级书目”模型：注释 story 里的旧块不再有效。
    deleteBibliographyFieldsInNoteStories()
  }
  catch (error) {
    removeFieldSafely(pendingField)
    throw error
  }
}

/**
 * 尾注区全局书目（对应 VBA AddEndnoteGlobalBibliography）。
 *
 * 尾注 story 在最后一个尾注之后结束，因此这里的块是文档级书目：忽略 ChapterBreak
 * 与章节级样式覆盖，使用全局文档偏好。宿主把末尾插入的段落算进最后一个 note，
 * 这是已知宿主限制，接受。
 *
 * 顺序约束：必须请求成功且插入目标存在之后才删除旧块，避免请求失败/没有尾注区时
 * 丢掉文档里已有的书目。
 */
async function addEndnoteGlobalBibliography(): Promise<void> {
  const pref = getDocumentPreference()
  if (!pref) {
    alert(t("bibliography.noStyle"))
    return
  }

  await withProgress(t("bibliography.progressReason"), async () => {
    const contexts = collectNotePairContexts(collectAllNoteCitations())
    if (contexts.length === 0) {
      alert(t("bibliography.noCitationInRange"))
      return
    }
    const response = await request("refresh", {
      documentId: getDocumentId(),
      style: asStyleBinding(pref.style),
      contexts,
      syncItems: pref.syncItems,
    })
    if (!response) {
      // 用户取消：静默返回，保留已有书目块。
      return
    }
    const lines = response.bibliography.filter((line) =>
      isBibliographyTitle(line) || isBibliographyEntry(line),
    )
    if (lines.length === 0) {
      alert(t("bibliography.invalidBibliographyLine"))
      return
    }

    // 目标校验必须在删除旧块之前完成：没有尾注 story 时不能清空文档。
    if (!getNoteStoryRange(NOTE_TYPE_ENDNOTE)) {
      alert(t("bibliography.endnoteStoryMissing"))
      return
    }

    // 切换为全局模型：主正文与注释 story 里都不能再有书目块。
    deleteExistingBibliography(wps.ActiveDocument.Content)
    deleteBibliographyFieldsInNoteStories()

    // 删除可能缩短了 story，重新取末尾；宿主实测：story 末尾是 story.End - 1。
    const story = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
    if (!story) {
      return
    }
    const tail = duplicateRangeLike(story, story.End - 1, story.End - 1)
    tail.InsertParagraphAfter()
    const refreshed = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
    if (!refreshed) {
      return
    }
    const insertRange = duplicateRangeLike(refreshed, refreshed.End - 1, refreshed.End - 1)
    insertBibliography(insertRange, lines, pref)
  })
}

function getActionMode(): ActionMode | null {
  const range = wps.Selection.Range.Duplicate
  if (range.Fields.Count === 0) {
    range.Collapse(wps.Enum.wdCollapseEnd)
    return {
      type: "add",
      range,
    }
  }
  if (range.Fields.Count > 1) {
    alert(t("bibliography.multipleFields"))
    return null
  }
  range.Collapse(wps.Enum.wdCollapseStart)
  const field = range.Fields.Item(1)
  const data = readFieldData(field)
  if (!isBibliographyEntry(data)) {
    alert(t("bibliography.notBanyanBibliographyEntry"))
    return null
  }
  return {
    type: "edit",
    field,
  }
}

// --- 引注 context 收集 -----------------------------------------------------

/**
 * 收集某个主正文范围内的 context：范围内的正文引注 + 范围内的脚注/尾注引注。
 * 与 VBA 的 CollectCitationContexts 一致，同一 id 后出现者覆盖（并排到最后）。
 */
function collectCitationContexts(range: Wps.Range): HostCitationContext[] {
  const byId = new Map<string, HostCitationContext>()
  addIntextContexts(range, byId)
  addNotePairContexts(collectNoteCitationsInRange(range), byId)
  return [...byId.values()]
}

/**
 * strict 章节范围的 context（对应 VBA CollectScopeCitationContexts）：
 * 章节范围内的正文引注 + strict 规则解析出的单个 Word 小节里的尾注引注。
 */
function collectScopeCitationContexts(scope: NoteBibliographyScope): HostCitationContext[] {
  const byId = new Map<string, HostCitationContext>()
  if (scope.chapterRange) {
    addIntextContexts(scope.chapterRange, byId)
  }
  addNotePairContexts(scope.notePairs, byId)
  return [...byId.values()]
}

function addIntextContexts(range: Wps.Range, byId: Map<string, HostCitationContext>): void {
  for (const pair of collectIntextCitationFieldsInRange(range)) {
    const data = readFieldData<IntextCitation>(pair.field)
    if (!isIntextCitation(data)) {
      continue
    }
    addContextById(byId, buildCitationContext(pair.field, data.source, pair.id))
  }
}

function addNotePairContexts(
  pairs: NoteCitationFieldPair[],
  byId: Map<string, HostCitationContext>,
): void {
  for (const pair of pairs) {
    const data = readFieldData<NoteCitation>(pair.field)
    if (!isNoteCitation(data)) {
      continue
    }
    addContextById(byId, buildCitationContext(pair.field, data.source, pair.id, pair.kind))
  }
}

function collectNotePairContexts(pairs: NoteCitationFieldPair[]): HostCitationContext[] {
  const byId = new Map<string, HostCitationContext>()
  addNotePairContexts(pairs, byId)
  return [...byId.values()]
}

function addContextById(byId: Map<string, HostCitationContext>, context: HostCitationContext): void {
  if (!context.id) {
    return
  }
  // 对应 VBA Dictionary 的 Remove + Add：覆盖时排到最后。
  if (byId.has(context.id)) {
    byId.delete(context.id)
  }
  byId.set(context.id, context)
}

// --- 书目域收集与删除 -------------------------------------------------------

export function collectBibliographyFieldsInRange(range: Wps.Range): Wps.Field[] {
  return collectBibliographyFieldsCore(range, true)
}

/**
 * 书目行由样式生成、不由用户直接编辑：id 缺失（代码被改坏）或已被占用（用户
 * 粘贴了一行）的行根本不算行，整行删除后继续处理其余行。
 *
 * 删除会移动后面所有内容，因此删完重新收集一次；第二遍不再删非法行，让它们
 * 交给下游的 id 校验处理，而不是产出一个错误的 diff。
 */
function collectBibliographyFieldsCore(range: Wps.Range, dropIllegal: boolean): Wps.Field[] {
  const result: Wps.Field[] = []
  const seen = new Set<string>()
  const illegal: Wps.Field[] = []

  // 集合与计数只取一次；删除在循环之后进行，遍历期间集合不变。
  const fields = range.Fields
  const count = fields.Count
  for (let i = 1; i <= count; i += 1) {
    const field = fields.Item(i)
    if (field.Type !== wps.Enum.wdFieldAddin) {
      continue
    }
    // 只按域代码分类：不读 Field.Data（与 VBA 的收集器一致）。
    const parsed = getBanyanFieldCode(field)
    if (!parsed || parsed.kind !== "bibliography") {
      continue
    }

    if (parsed.id.length === 0 || seen.has(parsed.id)) {
      if (dropIllegal) illegal.push(field)
      else result.push(field)
      continue
    }

    seen.add(parsed.id)
    result.push(field)
  }

  if (illegal.length > 0) {
    deleteBibliographyLines(illegal)
    return collectBibliographyFieldsCore(range, false)
  }
  return result
}

/**
 * 取域所在 story 的“普通”范围（主正文用 `ActiveDocument.Range()`，注释 story 用
 * 其 story range）。
 *
 * WPS 实测：从 `Field.Code` 派生的范围不具备正常整块语义——`Range.Text` 只给域代码，
 * 截断到 `Result.End` 后被当作“只删结果文本”，`Delete()` 会留下域结构的开始/结束
 * 标记。因此删整行必须从 story 的普通范围派生。
 */
function createStoryBaseRange(field: Wps.Field): Wps.Range | null {
  try {
    const storyType = field.Result.StoryType
    if (storyType === wps.Enum.wdMainTextStory) {
      return wps.ActiveDocument.Range().Duplicate
    }
    const noteType = noteTypeFromStoryType(storyType)
    if (!noteType) return null
    const story = getNoteStoryRange(noteType)
    return story ? story.Duplicate : null
  }
  catch {
    return null
  }
}

/**
 * 删除一整行：域（域代码 + 域结果）加上紧随其后的段落分隔符。
 *
 * 只删这一行本身，而不是整个段落：段落里若混入了别的内容，把它们留在原地即可
 * ——书目行按设计自成一段，即使真的被误删，后续刷新也会重建。尾随分隔符不存在
 * 或不是段落标记时只删域本身。倒序删除避免前面的删除使后面的域位置引用失效。
 *
 * 先 `Field.Delete()` 删整个域（含开始/结束标记），再检查原域起点处是否是段落
 * 分隔符并一并删除：不能只按 `Result.End` 截断范围，WPS 会留下域结构残骸。
 */
function deleteBibliographyLines(fields: Wps.Field[]): void {
  for (let i = fields.length - 1; i >= 0; i -= 1) {
    const field = fields[i]
    try {
      if (field.Locked) field.Locked = false
      // 位置与 story 基座必须在删域之前读取（删域后 Field 失效）。
      const base = createStoryBaseRange(field)
      const start = Math.min(field.Code.Start, field.Result.Start) - 1
      field.Delete()
      // 删域后原起点处的字符就是“紧随其后的字符”：是段落分隔符时一起删掉。
      if (base && start >= base.Start && start < base.End) {
        const tail = duplicateRangeLike(base, start, start + 1)
        if (String(tail.Text ?? "") === "\r") {
          tail.Delete()
        }
      }
    }
    catch (error) {
      logWarn("Bibliography", "Failed to delete an illegal bibliography line.", error)
    }
  }
}

/** 书目行 id 来自域代码（契约）。 */
export function getBibliographyFieldId(field: Wps.Field): string {
  const parsed = getBanyanFieldCode(field)
  return parsed && parsed.kind === "bibliography" ? parsed.id : ""
}

/** 书目块在所属 story 里的边界（跨 story 时坐标不可混用）。 */
function getFieldStoryBounds(field: Wps.Field): { start: number, end: number } | null {
  try {
    const storyType = field.Result.StoryType
    if (storyType === wps.Enum.wdMainTextStory) {
      const content = wps.ActiveDocument.Content
      return { start: content.Start, end: content.End }
    }
    const noteType = noteTypeFromStoryType(storyType)
    if (!noteType) return null
    const story = getNoteStoryRange(noteType)
    return story ? { start: story.Start, end: story.End } : null
  }
  catch {
    return null
  }
}

type BibliographyMatch = { oldIndex: number; nextIndex: number }

type BibliographyBlockRange = { start: number; end: number }

/**
 * 以最小结构差异更新已有书目：未变化的域（含用户手工格式）保留，插入或删除的
 * 片段就地替换。返回 `null` 表示现有块无法安全建立索引，调用方应改走全量重建。
 *
 * 响应决定书目的最终性状：文档中未被 LIS 匹配到的现有行（旧版前端残留的空
 * id 域、用户复制出的重复 id 行）会随空隙修补一并删除，必要时整块替换，最终
 * 形状与全量刷新一致。
 */
export function updateBibliographyInPlace(
  range: Wps.Range,
  lines: BibliographyLine[],
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
): boolean | null {
  const fields = collectBibliographyFieldsInRange(range)
  if (fields.length === 0 || lines.length === 0) return null

  const currentIds = fields.map((field) => getBibliographyFieldId(field))
  const nextIds = lines.map((line) => getBibliographyLineId(line))
  const nextPositions = new Map<string, number>()
  for (let i = 0; i < nextIds.length; i += 1) {
    nextPositions.set(nextIds[i], i)
  }

  const structureChanged = currentIds.length !== nextIds.length
    || currentIds.some((id, index) => id !== nextIds[index])
  const matches = findBibliographyMatches(currentIds, nextPositions)

  if (structureChanged) {
    // 非连续块（多块或行间夹了其它内容）不能按“首域到末域”的块级范围删改，
    // 交给调用方整块重建（逐域删除 + 重新插入）。
    if (!isContiguousBibliographyBlock(fields)) {
      return null
    }
    // 之后的删改都会让 `ActiveDocument.Range()` 落到主正文 story；范围一律从调用方
    // 传入的范围派生（章节范围或尾注 story 范围）。
    const base = range.Duplicate
    if (matches.length === 0) {
      return replaceBibliographyBlock(fields, lines, pref, base)
    }
    if (!patchBibliographyGaps(fields, lines, pref, matches, base)) {
      return null
    }
  }

  let changed = structureChanged
  for (const match of matches) {
    const field = fields[match.oldIndex]
    const next = lines[match.nextIndex]
    if (updateBibliographyField(field, next, pref)) {
      changed = true
    }
  }
  return changed
}

function findBibliographyMatches(
  currentIds: string[],
  nextPositions: Map<string, number>,
): BibliographyMatch[] {
  const sequence: number[] = []
  const oldIndexes: number[] = []
  for (let oldIndex = 0; oldIndex < currentIds.length; oldIndex += 1) {
    const nextIndex = nextPositions.get(currentIds[oldIndex])
    if (nextIndex === undefined) continue
    sequence.push(nextIndex)
    oldIndexes.push(oldIndex)
  }
  if (sequence.length === 0) return []

  // 最长递增子序列：最大化保留现有域，只修补它们之间的空隙。
  const tails: number[] = []
  const tailSequenceIndexes: number[] = []
  const previous: number[] = new Array(sequence.length).fill(-1)
  for (let sequenceIndex = 0; sequenceIndex < sequence.length; sequenceIndex += 1) {
    let low = 0
    let high = tails.length
    while (low < high) {
      const middle = Math.floor((low + high) / 2)
      if (tails[middle] < sequence[sequenceIndex]) low = middle + 1
      else high = middle
    }
    if (low > 0) previous[sequenceIndex] = tailSequenceIndexes[low - 1]
    tails[low] = sequence[sequenceIndex]
    tailSequenceIndexes[low] = sequenceIndex
  }

  const result: BibliographyMatch[] = []
  let sequenceIndex = tailSequenceIndexes[tails.length - 1]
  while (sequenceIndex !== undefined && sequenceIndex >= 0) {
    result.push({ oldIndex: oldIndexes[sequenceIndex], nextIndex: sequence[sequenceIndex] })
    sequenceIndex = previous[sequenceIndex]
  }
  result.reverse()
  return result
}

function getBibliographyBlockRange(field: Wps.Field): BibliographyBlockRange | null {
  try {
    const bounds = getFieldStoryBounds(field)
    if (!bounds) return null
    const start = Math.max(
      bounds.start,
      Math.min(field.Code.Start, field.Result.Start) - 1,
    )
    // 连同书目域之间的段落分隔符一起纳入范围。
    const end = Math.min(bounds.end, field.Result.End + 1)
    return end >= start ? { start, end } : null
  }
  catch {
    return null
  }
}

/**
 * 判断收集到的书目域是否构成一个连续的块。
 *
 * Banyan 的书目每行自成一段，因此连续块的“首域到末域”范围段落数等于行数。
 * 行间夹了其它内容、或范围里同时存在多个块（分节尾注模式下同一章可含多个
 * Word 小节）时返回 false：调用方必须走逐域删除，不能按首末域一次删掉整段。
 */
function isContiguousBibliographyBlock(fields: Wps.Field[]): boolean {
  if (fields.length <= 1) return true
  try {
    const start = getWholeFieldRange(fields[0]).Start
    const end = getWholeFieldRange(fields[fields.length - 1]).End
    if (end <= start) return false
    const block = duplicateRangeLike(fields[0].Code, start, end)
    return block.Paragraphs.Count === fields.length
  }
  catch {
    return false
  }
}

function patchBibliographyGaps(
  fields: Wps.Field[],
  lines: BibliographyLine[],
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
  matches: BibliographyMatch[],
  base: Wps.Range,
): boolean {
  for (let gap = matches.length; gap >= 0; gap -= 1) {
    const previousOld = gap === 0 ? -1 : matches[gap - 1].oldIndex
    const previousNext = gap === 0 ? -1 : matches[gap - 1].nextIndex
    const followingOld = gap === matches.length ? fields.length : matches[gap].oldIndex
    const followingNext = gap === matches.length ? lines.length : matches[gap].nextIndex
    const oldGapCount = followingOld - previousOld - 1
    const nextGapCount = followingNext - previousNext - 1
    if (oldGapCount === 0 && nextGapCount === 0) continue

    const firstOld = previousOld < 0 ? fields[0] : fields[previousOld]
    const lastOld = followingOld >= fields.length ? fields[fields.length - 1] : fields[followingOld]
    const firstRange = getBibliographyBlockRange(firstOld)
    const lastRange = getBibliographyBlockRange(lastOld)
    if (!firstRange || !lastRange) return false

    const start = previousOld < 0 ? firstRange.start : getBibliographyBlockRange(fields[previousOld])?.end
    const end = followingOld >= fields.length ? lastRange.end : getBibliographyBlockRange(fields[followingOld])?.start
    if (start === undefined || end === undefined || end < start) return false

    const gapRange = duplicateRangeLike(base, start, end)
    if (end > start) gapRange.Delete()

    const insertRange = duplicateRangeLike(base, start, start)
    if (!insertBibliographyLines(
      insertRange,
      lines,
      previousNext + 1,
      followingNext - 1,
      pref,
      previousOld > 0,
      followingOld < fields.length && nextGapCount > 0,
    )) {
      return false
    }
  }
  return true
}

function replaceBibliographyBlock(
  fields: Wps.Field[],
  lines: BibliographyLine[],
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
  base: Wps.Range,
): boolean {
  const firstRange = getBibliographyBlockRange(fields[0])
  const lastRange = getBibliographyBlockRange(fields[fields.length - 1])
  if (!firstRange || !lastRange) return false

  const block = duplicateRangeLike(base, firstRange.start, lastRange.end)
  block.Delete()
  const insertRange = duplicateRangeLike(base, firstRange.start, firstRange.start)
  return insertBibliographyLines(insertRange, lines, 0, lines.length - 1, pref, false, false)
}

function updateBibliographyField(
  field: Wps.Field,
  next: BibliographyLine,
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
): boolean {
  const nextJson = JSON.stringify(next)
  if (nextJson.length === 0) return false

  // 一次读取：先用文本判定无变化（懒解析），不同才需要解析后的对象。
  const { text, data: current } = readFieldDataWithText<BibliographyLine>(field)
  // 没有数据（残留域）或数据无法解析时保持原样：不去猜它本来应该是什么。
  if (text.length === 0 || !current) return false
  // 直接用 `===`：JS 的字符串比较自带长度短路，不需要 VBA 那样的 FieldTextEquals 封装。
  if (text === nextJson) return false

  const contentChanged = !fieldContentEquals(current, next)
  const expectedStyle = isBibliographyTitle(next)
    ? pref.bibliographyTitleStyle
    : pref.bibliographyEntryStyle

  field.Data = nextJson
  if (contentChanged) {
    renderStyledFieldWithData(
      field,
      (target) => applyStyleToField(target, expectedStyle, "paragraph"),
      next,
      next.content,
    )
  }
  if (isBibliographyEntry(next)) {
    addBookmarkToField(field, getBibliographyBookmarkName(next.id))
  }
  return true
}

/**
 * 把章节设置里的 Word 段落样式名套用到目标范围内的书目域。
 *
 * 样式名是章节级设置，与后端响应内容无关：这里只写域的段落样式，不改写
 * `Field.Data`、也不重渲染富文本内容，用户对内容做的局部格式因此得以保留。
 *
 * 返回实际发生样式写入的域数量。
 */
export function applyBibliographyStyles(
  range: Wps.Range,
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
): number {
  const fields = collectBibliographyFieldsInRange(range)
  let applied = 0
  for (const field of fields) {
    const data = readFieldData(field)
    const styleName = isBibliographyTitle(data)
      ? pref.bibliographyTitleStyle
      : isBibliographyEntry(data)
        ? pref.bibliographyEntryStyle
        : ""
    if (applyStyleToField(field, styleName, "paragraph")) {
      applied += 1
    }
  }
  return applied
}

/**
 * 设置对话框保存路径：把刚保存的样式名套用到当前章节的书目域。
 *
 * 只套用样式名，不改写 `Field.Data`、也不重渲染内容——样式名是章节级设置，
 * 与后端响应无关。
 *
 * 全局尾注模式下唯一的书目块在尾注 story 里，主正文用选区版章节范围（注释
 * story 内会映射回引用标记）。
 *
 * 返回实际发生样式写入的域数量。
 */
export async function applyChapterBibliographyStyles(
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
): Promise<number> {
  const range = isEndnoteGlobalMode()
    ? getNoteStoryRange(NOTE_TYPE_ENDNOTE)
    : getUpdateRangeForSelection()
  if (!range) {
    return 0
  }
  return withProgress(t("bibliography.styleProgressReason"), () =>
    withBatchUpdate("Banyan Styles", () => applyBibliographyStyles(range, pref)),
  )
}

function insertBibliographyLines(
  range: Wps.Range,
  lines: BibliographyLine[],
  firstIndex: number,
  lastIndex: number,
  pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string },
  separatorBeforeFirst: boolean,
  separatorAfterLast: boolean,
): boolean {
  if (firstIndex > lastIndex) return true
  const caret = range.Duplicate
  caret.Collapse(wps.Enum.wdCollapseStart)

  for (let i = firstIndex; i <= lastIndex; i += 1) {
    // 行间用段落分隔符隔开；插入点不在行首时首行也要补（VBA 的
    // separatorBeforeFirst），否则新块会并进上一行所在的段落。
    if ((i === firstIndex && separatorBeforeFirst) || i > firstIndex) {
      caret.InsertAfter("\r")
      caret.Collapse(wps.Enum.wdCollapseEnd)
    }

    const line = lines[i]
    const field = caret.Fields.Add(
      caret,
      wps.Enum.wdFieldAddin,
      bibliographyFieldCode(getBibliographyLineId(line)),
      false,
    )
    field.Data = JSON.stringify(line)
    const styleName = isBibliographyTitle(line)
      ? pref.bibliographyTitleStyle
      : pref.bibliographyEntryStyle
    renderStyledFieldWithData(
      field,
      (target) => applyStyleToField(target, styleName, "paragraph"),
      line,
      line.content,
    )
    if (isBibliographyEntry(line)) {
      addBookmarkToField(field, getBibliographyBookmarkName(line.id))
    }

    // 光标移到域之后（见 getWholeFieldRange）：`Field.Result` 在域内部，直接用它会把
    // 下一行卷进当前域的结果范围。
    const after = getWholeFieldRange(field)
    after.Collapse(wps.Enum.wdCollapseEnd)
    caret.SetRange(after.Start, after.End)
  }

  if (separatorAfterLast) {
    caret.InsertAfter("\r")
  }
  return true
}

export function deleteExistingBibliography(range: Wps.Range): boolean {
  const bibliographyFields = collectBibliographyFieldsInRange(range)

  if (bibliographyFields.length === 0) return false

  // Banyan 生成的书目是一段连续的 ADDIN 域，安全时一次宿主调用删掉整段；
  // 混有其它内容、跨多个块或边界不确定时退回较慢的逐域清理。
  const first = bibliographyFields[0]
  const last = bibliographyFields[bibliographyFields.length - 1]
  try {
    // 按“整个域”的边界删除（同 VBA 的 ReplaceBibliography）：只删到 `Result.End` 会
    // 残留域标记。范围从域自己的 Code 派生，注释 story 内同样成立。
    const start = getWholeFieldRange(first).Start
    const end = getWholeFieldRange(last).End
    const block = duplicateRangeLike(first.Code, start, end)
    let onlyBibliographyFields = isContiguousBibliographyBlock(bibliographyFields)
      && block.Fields.Count === bibliographyFields.length
    for (let i = 1; onlyBibliographyFields && i <= block.Fields.Count; i += 1) {
      onlyBibliographyFields = fieldHasCodeKind(block.Fields.Item(i), "bibliography")
    }
    if (onlyBibliographyFields && end > start) {
      block.Delete()
      if (collectBibliographyFieldsInRange(range).length === 0) return true
    }
  }
  catch {
    // WPS 拿不到稳定的连续范围时，退回下面的逐域删除。
  }

  // 必须删除整个域：只删除 Result 会残留域代码，导致 collectBibliographyFieldsInRange
  // 仍能检测到这些域，旧的参考文献表无法被完全清除。
  // 同时倒序删除，避免前面域的删除使后面域的位置引用失效；
  // removeFieldSafely 保证单个域失败不影响其余域的清理。
  for (let i = bibliographyFields.length - 1; i >= 0; i--) {
    removeFieldSafely(bibliographyFields[i])
  }
  return true
}

/**
 * 删除注释 story 里的书目域（脚注/尾注转换残留、模型切换清理）。
 * 不传 noteType 时两种都清。
 *
 * 先用 story 级范围做一次廉价探测：没有书目域时完全不遍历 notes。确认存在后
 * 逐条注释删除（不能跨注释取连续块，否则会把中间的 note 正文一起删掉）。
 */
export function deleteBibliographyFieldsInNoteStories(noteType?: NoteType): number {
  let removed = 0
  if (!noteType || noteType === NOTE_TYPE_FOOTNOTE) {
    removed += deleteBibliographyFieldsInNoteStory(NOTE_TYPE_FOOTNOTE)
  }
  if (!noteType || noteType === NOTE_TYPE_ENDNOTE) {
    removed += deleteBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE)
  }
  return removed
}

function deleteBibliographyFieldsInNoteStory(noteType: NoteType): number {
  // 尾注区全局书目是唯一合法的 note story 书目；脚注 story 里永远非法。
  const notes = noteType === NOTE_TYPE_ENDNOTE
    ? wps.ActiveDocument.Endnotes
    : wps.ActiveDocument.Footnotes
  let noteCount = 0
  try {
    noteCount = notes.Count
  }
  catch {
    return 0
  }
  if (noteCount === 0) {
    return 0
  }

  // story 范围可用时先做一次廉价探测：没有书目域就完全不遍历 notes。宿主未暴露
  // 该 story（旧实现可能只支持尾注 story）时退回逐条注释探测，保证残留仍能被清理。
  const story = getNoteStoryRange(noteType)
  if (story && collectBibliographyFieldsInNoteStory(noteType).length === 0) {
    return 0
  }

  let removed = 0
  try {
    // 集合与计数只取一次；倒序遍历（同 VBA 的 note 清理顺序）。
    for (let i = noteCount; i >= 1; i -= 1) {
      const note = noteType === NOTE_TYPE_ENDNOTE
        ? (notes as Wps.Endnotes).Item(i)
        : (notes as Wps.Footnotes).Item(i)
      if (deleteExistingBibliography(note.Range)) {
        removed += 1
      }
    }
  }
  catch (error) {
    logWarn("Bibliography", "Failed to delete bibliography fields in a note story.", error)
  }
  return removed
}

export function insertBibliography(range: Wps.Range, lines: BibliographyLine[], pref: { bibliographyTitleStyle: string, bibliographyEntryStyle: string }) {
  const caret = range.Duplicate
  caret.Collapse(wps.Enum.wdCollapseEnd)
  for (let i = 0; i < lines.length; i++) {
    const line = lines[i]
    const field = caret.Fields.Add(
      caret,
      wps.Enum.wdFieldAddin,
      bibliographyFieldCode(getBibliographyLineId(line)),
      false,
    )
    if (isBibliographyTitle(line)) {
      field.Data = JSON.stringify(line)
      renderStyledFieldWithData(
        field,
        (field) => applyStyleToField(field, pref.bibliographyTitleStyle, "paragraph"),
        line,
        line.content,
      )
    }
    else if (isBibliographyEntry(line)) {
      field.Data = JSON.stringify(line)
      renderStyledFieldWithData(
        field,
        (field) => applyStyleToField(field, pref.bibliographyEntryStyle, "paragraph"),
        line,
        line.content,
      )
      addBookmarkToField(field, getBibliographyBookmarkName(line.id))
    }

    if (i < lines.length - 1) {
      // 从域之后插入分隔符（见 getWholeFieldRange）：`Field.Result` 在域内部，直接用它
      // 会把分隔符卷进结果范围。
      const after = getWholeFieldRange(field)
      after.Collapse(wps.Enum.wdCollapseEnd)
      after.InsertAfter("\r")
      after.Collapse(wps.Enum.wdCollapseEnd)
      caret.SetRange(after.Start, after.End)
    }
  }
}

function createPendingBibliographyField(
  range: Wps.Range,
  pref: { bibliographyTitleStyle: string },
): Wps.Field {
  const cursor = range.Duplicate
  cursor.Collapse(wps.Enum.wdCollapseEnd)
  const line = createPendingBibliographyLine()
  const field = cursor.Fields.Add(
    cursor,
    wps.Enum.wdFieldAddin,
    bibliographyFieldCode(line.id),
    false,
  )
  field.Data = JSON.stringify(line)
  renderStyledFieldWithData(
    field,
    (field) => applyStyleToField(field, pref.bibliographyTitleStyle, "paragraph"),
    line,
    line.content,
  )
  return field
}
