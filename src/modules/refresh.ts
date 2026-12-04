import type { IntextCitation, NoteCitation } from "../typings/style"
import type { RefreshDataWithWarnings, RefreshWarning } from "../typings/extensions"
import type {
  HostCitationContext,
  NoteCitationFieldPair,
  NoteHandle,
  NoteType,
} from "../utils/field"
import {
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  applyIntextCitationStyle,
  buildCitationContext,
  collectAllNoteCitations,
  collectIntextCitationFieldsInRange,
  collectNoteCitationsInRange,
  duplicateRangeLike,
  fieldContentEquals,
  getNoteStoryRange,
  getWholeFieldRange,
  hasBibliographyInEndnoteStory,
  endnoteLocation,
  isBibliographyEntry,
  isBibliographyTitle,
  isIntextCitation,
  isNoteCitation,
  migrateIntextCitationsToNotes,
  migrateNoteCitationsToIntext,
  noteTypeForNewNote,
  noteTypeInDocument,
  readFieldData,
  readFieldDataWithText,
  rebuildNoteCitationAtRange,
  renderStyledFieldWithData,
  restoreMainTextAfterNote,
  richTextEquals,
} from "../utils/field"
import { RefreshResponseData } from "../typings/http"
import {
  describeRequestError,
  getDocumentId,
  isRequestError,
  request,
  type BanyanRequestError,
} from "../utils/http"
import { withPreservedSourceDecisions } from "../utils/decisions"
import { useI10n } from "../utils/i10n"
import { logError, logWarn } from "../utils/log"
import { withProgress } from "../utils/progress"
import type { Preference, PrefStyle, StyleOptionValues } from "./preference"
import { asStyleBinding, getDocumentPreference, getPreference, normalizeNoteTypePreference } from "./preference"
import { findPreviousChapterBreak, getNoteBibliographyScope, getUpdateRange, getUpdateRangeForSelection } from "./chapter-break"
import { notifyTaskpaneCitationsRefreshed } from "./taskpane"
import {
  collectBibliographyFieldsInRange,
  deleteBibliographyFieldsInNoteStories,
  deleteExistingBibliography,
  insertBibliography,
  updateBibliographyInPlace,
} from "./bibliography"
import { withBatchUpdate } from "../utils/batch-update"

const REFRESH_MESSAGE_ZH = {
  progressReason: "正在刷新引注...",
  failedRequestsSuffix: "（共 {count} 个请求失败，已显示第一个错误。）",
  warningStatus: "{count} 个条目不可访问，刷新结果使用了文档内缓存。",
  genericError: "刷新未完成，请重试；若持续失败，请查看 Zotero 调试日志。",
}
const REFRESH_MESSAGE_EN = {
  progressReason: "Refreshing citations...",
  failedRequestsSuffix: "({count} requests failed in total; the first error is shown.)",
  warningStatus: "{count} inaccessible item(s); the refresh used the cached item data.",
  genericError: "The refresh did not complete. Retry; if it happens again, check the Zotero debug log.",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { refresh: REFRESH_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { refresh: REFRESH_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { refresh: REFRESH_MESSAGE_EN },
})

function sameStyleOptions(
  previous: StyleOptionValues | undefined,
  next: StyleOptionValues | undefined,
): boolean {
  const previousOptions = previous ?? {}
  const nextOptions = next ?? {}
  const previousKeys = Object.keys(previousOptions).sort()
  const nextKeys = Object.keys(nextOptions).sort()
  if (previousKeys.length !== nextKeys.length) {
    return false
  }
  return previousKeys.every((key, index) =>
    key === nextKeys[index] && previousOptions[key] === nextOptions[key]
  )
}

function isSameStyle(
  previousStyle: PrefStyle | undefined,
  nextStyle: PrefStyle,
): boolean {
  if (!previousStyle) {
    return false
  }

  return previousStyle.id === nextStyle.id
    && previousStyle.title === nextStyle.title
    && previousStyle.citationType === nextStyle.citationType
    && sameStyleOptions(previousStyle.options, nextStyle.options)
}

function indexCitationResponses(citations: RefreshResponseData["citations"]): Map<string, RefreshResponseData["citations"][number]> {
  const index = new Map<string, RefreshResponseData["citations"][number]>()
  for (const citation of citations) {
    index.set(citation.id, citation)
  }
  return index
}

// --- Per-action refresh reporting -----------------------------------------
//
// WPS runs asynchronously: one "refresh" click can issue several `/refresh`
// requests (one per chapter, plus one per section-end bibliography block), and
// the old code raised an alert per failed request. Failures are now collected by
// the action that owns the click and presented once. Warnings never block: they
// are merged, logged, written to the status bar and kept for the document item
// check.

/** A deduplicated request failure; `code` is the backend error code. */
export type RefreshFailure = {
  code: string
  message: string
}

export type RefreshActionReport = {
  /** Number of failed requests (not deduplicated; a chapter loop can repeat a code). */
  failedRequests: number
  /** Distinct failures in first-seen order (usually one). */
  failures: RefreshFailure[]
  /** Deduplicated non-fatal warnings collected from every response. */
  warnings: RefreshWarning[]
  cancelled: boolean
}

export type RefreshActionOutcome<T> = {
  result: T
  report: RefreshActionReport
}

/** Warnings from the most recent refresh requests; the B1 UI reads this later. */
let lastRefreshWarnings: RefreshWarning[] = []
let activeReport: RefreshActionReport | null = null
let actionDepth = 0

function createRefreshReport(): RefreshActionReport {
  return {
    failedRequests: 0,
    failures: [],
    warnings: [],
    cancelled: false,
  }
}

/** Warnings recorded by the latest refresh requests (deduplicated). */
export function getLastRefreshWarnings(): RefreshWarning[] {
  return lastRefreshWarnings
}

function isRefreshWarning(value: unknown): value is RefreshWarning {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return false
  }
  const row = value as Record<string, unknown>
  return row.code === "inaccessible-item"
    && typeof row.contextId === "string"
    && typeof row.uri === "string"
    && typeof row.reason === "string"
}

function warningKey(warning: RefreshWarning): string {
  return `${warning.code}|${warning.reason}|${warning.uri}|${warning.contextId}`
}

function recordRefreshWarnings(raw: unknown): void {
  if (!Array.isArray(raw)) {
    return
  }

  const report = activeReport
  const known = new Set(lastRefreshWarnings.map(warningKey))
  const merged = report ? new Set(report.warnings.map(warningKey)) : null
  for (const value of raw) {
    if (!isRefreshWarning(value)) {
      continue
    }
    const key = warningKey(value)
    if (!known.has(key)) {
      known.add(key)
      lastRefreshWarnings.push(value)
    }
    if (report && merged && !merged.has(key)) {
      merged.add(key)
      report.warnings.push(value)
    }
  }
}

/**
 * Record a failed `/refresh` request into the current action.
 *
 * Called from `requestRefresh`, so every chapter/bibliography request is
 * covered. A failure without an active action (a direct `refresh()` call from
 * automation) is only logged; the caller did not ask for a user prompt.
 */
function recordRefreshFailure(error: BanyanRequestError): void {
  const report = activeReport
  if (!report) {
    logWarn("Refresh", `Refresh request failed outside a refresh action: [${error.code}] ${error.message}`, error.detail)
    return
  }

  report.failedRequests += 1
  logWarn("Refresh", `Refresh request ${report.failedRequests} failed: [${error.code}] ${error.message}`, error.detail)
  if (error.code === "cancelled") {
    report.cancelled = true
    return
  }
  if (!report.failures.some((failure) => failure.code === error.code)) {
    report.failures.push({ code: error.code, message: describeRequestError(error) })
  }
}

/**
 * One readable message for a refresh report.
 *
 * Exported so the settings dialog can show the failure inside the dialog
 * instead of closing and losing the message behind a focus hand-off.
 */
export function describeRefreshReport(report: RefreshActionReport): string {
  const primary = report.failures[0]
  let message = primary ? primary.message : t("refresh.genericError")
  if (report.failedRequests > 1) {
    message += `\n${t("refresh.failedRequestsSuffix", { count: report.failedRequests })}`
  }
  return message
}

/** Present one action's report: a single alert for failures, status bar for warnings. */
function presentRefreshReport(report: RefreshActionReport): void {
  if (report.warnings.length > 0) {
    const message = t("refresh.warningStatus", { count: report.warnings.length })
    logWarn("Refresh", message, report.warnings)
    try {
      // Non-blocking by design: warnings never stop the refresh or ask for input.
      Application.StatusBar = message
    }
    catch {
      // Some hosts do not expose the status bar; the log still records warnings.
    }
  }

  if (report.failedRequests > 0 && !report.cancelled) {
    alert(describeRefreshReport(report))
  }
}

/**
 * Run one refresh user action.
 *
 * Nesting is allowed (an action may call `refresh()`/`refreshAll()` several
 * times); only the outermost call owns the report and presents it. Pass
 * `present: false` when the caller will present the report itself (the settings
 * dialog keeps the failure inside its own window).
 */
export async function runRefreshAction<T>(
  operation: () => Promise<T>,
  options: { present?: boolean } = {},
): Promise<RefreshActionOutcome<T>> {
  const isRoot = actionDepth === 0
  if (isRoot) {
    activeReport = createRefreshReport()
    lastRefreshWarnings = []
  }
  actionDepth += 1

  let result: T | undefined
  let thrown: unknown
  let didThrow = false
  try {
    result = await operation()
  }
  catch (error) {
    didThrow = true
    thrown = error
  }
  finally {
    actionDepth -= 1
  }

  const report = activeReport ?? createRefreshReport()
  if (isRoot) {
    activeReport = null
    if (options.present !== false) {
      presentRefreshReport(report)
    }
  }

  if (didThrow) {
    throw thrown
  }
  return { result: result as T, report }
}


/**
 * 文档的尾注模式（对应 VBA 的 FieldIsEndnoteGlobalMode / FieldIsEndnoteSectionMode）：
 * - "global"：文档末尾尾注，或尾注 story 里已有文档级书目块（忽略章节覆盖）；
 * - "section"：有 Banyan 尾注引注，但尾注按节渲染且尾注区没有全局块；
 * - "none"：没有 Banyan 尾注引注（脚注 / in-text 路径）。
 *
 * 一次算清：三个判定原本各自遍历 note 集合与 story，按章节循环时不能重复付这个成本。
 */
type EndnoteMode = "none" | "section" | "global"

function resolveEndnoteMode(): EndnoteMode {
  if (noteTypeInDocument() !== NOTE_TYPE_ENDNOTE) {
    return "none"
  }
  if (endnoteLocation() === "endOfDocument" || hasBibliographyInEndnoteStory()) {
    return "global"
  }
  return "section"
}

/**
 * 取刷新用的偏好：尾注区已有全局书目块时必须忽略章节覆盖
 * 必须忽略章节覆盖，否则章节级样式会污染唯一的全局块。
 */
async function getRefreshPreference(globalEndnoteMode: boolean): Promise<Preference | null> {
  if (globalEndnoteMode) {
    return getDocumentPreference()
  }
  return getPreference()
}

function moveCaretBeforeField(field: Wps.Field): void {
  const docStart = wps.ActiveDocument.Content.Start
  const caret = wps.ActiveDocument.Range().Duplicate
  let position = Math.min(field.Code.Start, field.Result.Start) - 1

  while (position > docStart) {
    caret.SetRange(position, position)
    if (caret.Fields.Count === 0) {
      caret.Select()
      return
    }
    position -= 1
  }

  caret.SetRange(docStart, docStart)
  caret.Select()
}

/**
 * 刷新一个书目块。range 可以是主正文章节范围，也可以是尾注 story 范围：
 * 收集/替换/插入全部从传入范围或域自身派生，跨 story 不会混用正文坐标。
 */
async function refreshBibliographyInRange(
  range: Wps.Range,
  respond: RefreshResponseData,
  prefs: Preference,
): Promise<boolean> {
  if (!respond.bibliography || respond.bibliography.length === 0) {
    return false
  }

  const lines = respond.bibliography.filter((line) =>
    isBibliographyTitle(line) || isBibliographyEntry(line)
  )
  if (lines.length === 0) {
    return false
  }

  const bibliographyFields = collectBibliographyFieldsInRange(range)
  const firstBibliographyField = bibliographyFields[0]
  if (!firstBibliographyField) {
    return false
  }

  // 书目身份与顺序未变时保留现有域对象，避免普通刷新（只有源信息变化或什么都
  // 没变）把每条题录删掉重建。
  const inPlaceResult = updateBibliographyInPlace(range, lines, prefs)
  if (inPlaceResult !== null) {
    return inPlaceResult
  }

  // 重建插入点取域起点（`Result.Start` 在域内部，同 VBA 的 ReplaceBibliography）。
  const insertRange = getWholeFieldRange(firstBibliographyField)
  insertRange.Collapse(wps.Enum.wdCollapseStart)
  deleteExistingBibliography(range)
  insertBibliography(insertRange, lines, prefs)
  return true
}

/**
 * One chapter/block `/refresh` request.
 *
 * Request failures are recorded into the current refresh action and reported as
 * `null`, which is what every caller already handles ("skip this chapter").
 * Warnings are non-fatal and merged into the action report. Only unexpected
 * (non-request) errors still propagate.
 */
async function requestRefresh(
  prefs: Preference,
  contexts: HostCitationContext[],
  syncItems: boolean,
): Promise<RefreshResponseData | null> {
  try {
    const response = await request("refresh", {
      documentId: getDocumentId(),
      style: asStyleBinding(prefs.style),
      contexts,
      syncItems,
    })
    if (response) {
      recordRefreshWarnings((response as RefreshResponseData & RefreshDataWithWarnings).warnings)
    }
    return response
  }
  catch (error) {
    if (isRequestError(error)) {
      recordRefreshFailure(error)
      return null
    }
    throw error
  }
}

export async function onRefreshEvent() {
  try {
    await runRefreshAction(async () => {
      await withProgress(t("refresh.progressReason"), async () => {
        // 全局尾注模式下整套 note 池与唯一书目块都是文档级的，单章刷新没有意义。
        const globalEndnoteMode = resolveEndnoteMode() === "global"
        const pref = await getRefreshPreference(globalEndnoteMode)
        if (!pref) {
          logWarn("Refresh", "No style found, stopping refresh.")
          return
        }
        if (globalEndnoteMode || pref.refreshAll) {
          await refreshAll(pref.syncItems)
        }
        else {
          await refresh(undefined, pref.syncItems)
        }
        notifyTaskpaneCitationsRefreshed()
      })
    })
  }
  catch (error) {
    // Request failures are aggregated into the action report; this catch only
    // sees unexpected host/JS errors, which still deserve one prompt.
    logError("Refresh", "Refresh action failed.", error)
    alert(t("refresh.genericError"))
  }
}

/** Result of the refresh triggered by saving a new citation style. */
export type StyleChangeRefreshResult = {
  changed: boolean
  report: RefreshActionReport
}

export async function refreshForStyleChange(
  previousStyle: PrefStyle | undefined,
  nextStyle: PrefStyle,
): Promise<StyleChangeRefreshResult> {
  if (isSameStyle(previousStyle, nextStyle)) {
    return { changed: false, report: createRefreshReport() }
  }

  // `present: false`: the settings dialog shows the failure inside its own
  // window (closing it first would hide the message behind the host's focus
  // hand-off).
  const outcome = await runRefreshAction(
    () => withBatchUpdate("Banyan Refresh", () => withProgress(t("refresh.progressReason"), async () => {
      // 记下迁移前的选区（`getUpdateRange()` 以选区为锚），迁移后恢复，见 restoreRefreshSelection。
      const originalRange = wps.Selection.Range.Duplicate
      const originalStory = wps.Selection.StoryType

      // 尾注是文档级 note 池：只要文档已有尾注引注，或新样式的新注释种类是尾注，
      // 迁移/刷新都必须整篇进行，否则其它章节的域会留在旧类型里（同 VBA）。
      const documentPref = getDocumentPreference()
      const newNoteType = noteTypeForNewNote(normalizeNoteTypePreference(documentPref?.noteType))
      let endnoteInvolved = resolveEndnoteMode() !== "none"
      if (nextStyle.citationType === "note-citation" && newNoteType === NOTE_TYPE_ENDNOTE) {
        endnoteInvolved = true
      }

      if (previousStyle && previousStyle.citationType !== nextStyle.citationType) {
        if (endnoteInvolved) {
          if (nextStyle.citationType === "note-citation") {
            migrateIntextCitationsToNotes(wps.ActiveDocument.Content, newNoteType)
          }
          else {
            migrateNoteCitationsToIntext(wps.ActiveDocument.Content)
            deleteBibliographyFieldsInNoteStories()
          }
        }
        else {
          const rangeToMigrate = getUpdateRange()
          if (nextStyle.citationType === "note-citation") {
            migrateIntextCitationsToNotes(rangeToMigrate, newNoteType)
          }
          else {
            migrateNoteCitationsToIntext(rangeToMigrate)
          }
        }
        restoreRefreshSelection(originalRange, originalStory)
      }

      if (endnoteInvolved) {
        // 一次整篇刷新让尾注编号与书目范围跟选定的 note 模式保持一致。
        await refreshAll()
        notifyTaskpaneCitationsRefreshed()
        return true
      }

      const refreshed = await refresh(getUpdateRange())
      notifyTaskpaneCitationsRefreshed()
      return refreshed
    })),
    { present: false },
  )

  return { changed: outcome.result, report: outcome.report }
}

/**
 * 恢复样式切换前的选区（对应 VBA 的 RestoreRefreshSelection）。
 *
 * `getUpdateRange()` 以选区为锚计算本章范围，而迁移会挪动插入点；原选区不在正文时
 * 退回正文起点。
 */
function restoreRefreshSelection(originalRange: Wps.Range, originalStory: number): void {
  if (originalStory === wps.Enum.wdMainTextStory) {
    originalRange.Select()
    return
  }

  const caret = wps.ActiveDocument.Range().Duplicate
  const contentStart = wps.ActiveDocument.Content.Start
  caret.SetRange(contentStart, contentStart)
  caret.Select()
}

/** 刷新结束后尽力恢复选区：被清理的注释 story 可能让旧范围失效。 */
function restoreSelectionSafely(range: Wps.Range): void {
  try {
    range.Select()
  }
  catch (error) {
    logWarn("Refresh", "Failed to restore the selection after refresh.", error)
  }
}

export async function refresh(range?: Wps.Range, syncItems?: boolean): Promise<boolean> {
  return withBatchUpdate("Banyan Refresh", () => refreshInRange(range, syncItems))
}

async function refreshInRange(
  range?: Wps.Range,
  syncItems?: boolean,
  endnoteMode?: EndnoteMode,
): Promise<boolean> {
  const mode = endnoteMode ?? resolveEndnoteMode()
  const prefs = await getRefreshPreference(mode === "global")
  if (!prefs) {
    logWarn("Refresh", "No style found, stopping refresh.")
    return false
  }
  const effectiveSyncItems = syncItems ?? prefs.syncItems

  if (prefs.style.citationType === "intext-citation") {
    const targetRange = range ?? getUpdateRangeForSelection() ?? getUpdateRange()
    return refreshIntextRange(targetRange, prefs, effectiveSyncItems)
  }
  if (prefs.style.citationType === "note-citation") {
    if (mode === "global") {
      // 文档级 note 池：忽略传入的章节范围，一次请求刷新全部。
      return refreshEndnoteGlobal(prefs, effectiveSyncItems)
    }
    const targetRange = range ?? getUpdateRangeForSelection() ?? getUpdateRange()
    if (mode === "section") {
      return refreshEndnoteSectionRange(targetRange, prefs, effectiveSyncItems)
    }
    return refreshNoteRange(targetRange, prefs, effectiveSyncItems)
  }
  return true
}

// --- in-text 刷新 ----------------------------------------------------------

async function refreshIntextRange(
  targetRange: Wps.Range,
  prefs: Preference,
  syncItems: boolean,
): Promise<boolean> {
  const collected = collectIntextCitationFieldsInRange(targetRange)
  if (collected.length === 0) {
    logWarn("Refresh", "No intext citations found; deleting existing bibliography and stopping refresh.")
    const deletedBibliography = deleteExistingBibliography(targetRange)
    // in-text 样式不可能合法拥有注释 story 书目（脚注↔尾注转换残留）。
    const deletedNoteBibliography = deleteBibliographyFieldsInNoteStories() > 0
    return deletedBibliography || deletedNoteBibliography
  }

  // 请求阶段就把每个引注的数据读出来，并把已存文本缓存到 pair 上：更新阶段
  // 据此判定「无变化」而不再触碰 Field.Data（懒解析）。id 一律取收集阶段从
  // 域代码解析出的结果（重复项已在收集时重键）。
  const pairs: IntextRefreshPair[] = []
  const contexts: HostCitationContext[] = []
  for (const pair of collected) {
    const { text, data } = readFieldDataWithText<IntextCitation>(pair.field)
    if (!data || !isIntextCitation(data)) {
      logWarn("Refresh", `Could not read data of intext citation ${pair.id}, skipping.`)
      continue
    }
    const context = buildCitationContext(pair.field, data.source, pair.id)
    contexts.push(context)
    pairs.push({ field: pair.field, data, text, context })
  }
  if (pairs.length === 0) {
    logWarn("Refresh", "No readable intext citation data; skipping this chapter.")
    // 即便这一章没法请求，注释 story 里的书目在 in-text 样式下仍然非法。
    deleteBibliographyFieldsInNoteStories()
    return false
  }

  const respond = await requestRefresh(prefs, contexts, syncItems)
  if (!respond) {
    logWarn("Refresh", "Could not get response from /refresh, skipping this chapter.")
    return false
  }
  const responseIndex = indexCitationResponses(respond.citations)
  let didUpdateCitation = false
  for (const pair of pairs) {
    const updatedData = responseIndex.get(pair.context.id)
    if (!updatedData) {
      logWarn("Refresh", `No updated data found for citation with id ${pair.context.id}, skipping.`)
      continue
    }
    if (!isIntextCitation(updatedData)) {
      logWarn("Refresh", `Updated data for citation with id ${pair.context.id} is not a valid intext citation, skipping.`)
      continue
    }
    // 响应可能带回 decisions，也可能只回来 source（旧后端/其它路由）：写回前
    // 先把已有决策合并回来，避免刷新丢掉“忽略/已处理”的记录。
    const mergedData = withPreservedSourceDecisions(updatedData, pair.data)
    const nextJson = JSON.stringify(mergedData)
    if (nextJson.length === 0) {
      logWarn("Refresh", `Could not serialize updated data for citation with id ${pair.context.id}, skipping.`)
      continue
    }
    // 与请求前缓存的文本相同：整个域都不需要触碰。
    if (pair.text === nextJson) continue
    if (applyIntextCitationData(pair.field, mergedData, pair.data)) {
      didUpdateCitation = true
    }
  }
  // 顺带刷新已有的书目
  const bibliographyChanged = await refreshBibliographyInRange(targetRange, respond, prefs)
  const deletedNoteBibliography = deleteBibliographyFieldsInNoteStories() > 0
  return bibliographyChanged || didUpdateCitation || deletedNoteBibliography
}

// --- note 刷新 -------------------------------------------------------------

type IntextRefreshPair = {
  field: Wps.Field
  data: IntextCitation
  text: string
  context: HostCitationContext
}

type NoteRefreshPair = {
  note: NoteHandle
  kind: NoteType
  field: Wps.Field
  data: NoteCitation
  text: string
  context: HostCitationContext
}

/**
 * 请求阶段：读数据、缓存已存文本、构造带 `kind`（及尾注 page=0）的 context。
 * 无变化判定用缓存文本，更新阶段不再碰未变化的域。
 */
function buildNoteRefreshPairs(collected: NoteCitationFieldPair[]): NoteRefreshPair[] {
  const pairs: NoteRefreshPair[] = []
  for (const pair of collected) {
    const { text, data } = readFieldDataWithText<NoteCitation>(pair.field)
    if (!data || !isNoteCitation(data)) {
      logWarn("Refresh", `Could not read data of note citation ${pair.id}, skipping.`)
      continue
    }
    const context = buildCitationContext(pair.field, data.source, pair.id, pair.kind)
    pairs.push({
      note: pair.note,
      kind: pair.kind,
      field: pair.field,
      data,
      text,
      context,
    })
  }
  return pairs
}

/**
 * 共享的 note 刷新阶段：一次批量请求，然后倒序应用（重建 note 会移动范围）。
 * 只有请求成功时才给出 respond，调用方据此决定是否刷新书目。
 */
async function refreshNoteCitationsWithRequest(
  pairs: NoteRefreshPair[],
  prefs: Preference,
  syncItems: boolean,
): Promise<{ changed: boolean, respond: RefreshResponseData | null }> {
  const contexts = pairs.map((pair) => pair.context)
  const respond = await requestRefresh(prefs, contexts, syncItems)
  if (!respond) {
    logWarn("Refresh", "Could not get response from /refresh.")
    return { changed: false, respond: null }
  }
  const responseIndex = indexCitationResponses(respond.citations)
  let changed = false
  // 重建 note 会移动范围：倒序遍历。
  for (let i = pairs.length - 1; i >= 0; i -= 1) {
    const pair = pairs[i]
    const updatedData = responseIndex.get(pair.context.id)
    if (!updatedData) {
      logWarn("Refresh", `No updated data found for citation with id ${pair.context.id}, skipping.`)
      continue
    }
    if (!isNoteCitation(updatedData)) {
      logWarn("Refresh", `Updated data for citation with id ${pair.context.id} is not a valid note citation, skipping.`)
      continue
    }
    const mergedData = withPreservedSourceDecisions(updatedData, pair.data)
    const nextJson = JSON.stringify(mergedData)
    if (nextJson.length === 0) {
      logWarn("Refresh", `Could not serialize updated data for citation with id ${pair.context.id}, skipping.`)
      continue
    }
    if (pair.text === nextJson) continue
    if (applyNoteCitationData(pair.note, pair.field, mergedData, pair.data, pair.kind)) {
      changed = true
    }
  }
  return { changed, respond }
}

/**
 * footnote 模式（兼容混合文档：收集器同时返回范围内的脚注与尾注引注，同 VBA）。
 * 章节书目照旧刷新；注释 story 里的书目永远是转换残留，刷新后清掉。
 */
async function refreshNoteRange(
  targetRange: Wps.Range,
  prefs: Preference,
  syncItems: boolean,
): Promise<boolean> {
  const collected = collectNoteCitationsInRange(targetRange)
  let changed = false
  if (collected.length === 0) {
    logWarn("Refresh", "No note citations found; deleting existing bibliography and stopping refresh.")
    changed = deleteExistingBibliography(targetRange)
  }
  else {
    const pairs = buildNoteRefreshPairs(collected)
    if (pairs.length > 0) {
      const result = await refreshNoteCitationsWithRequest(pairs, prefs, syncItems)
      changed = result.changed
      if (result.respond) {
        const bibliographyChanged = await refreshBibliographyInRange(targetRange, result.respond, prefs)
        changed = bibliographyChanged || changed
      }
    }
  }
  // VBA 一致：脚注 story 里的书目永远非法，刷新顺带清理（脚注↔尾注转换残留）。
  if (deleteBibliographyFieldsInNoteStories() > 0) {
    changed = true
  }
  return changed
}

/**
 * 分节末尾尾注模式：先按章节范围批量更新 note 引注，再让主正文每个书目块
 * 按自己的 strict 章节范围独立请求并刷新（它们可能覆盖不同 Word 小节）。
 */
async function refreshEndnoteSectionRange(
  targetRange: Wps.Range,
  prefs: Preference,
  syncItems: boolean,
): Promise<boolean> {
  const collected = collectNoteCitationsInRange(targetRange)
  let didUpdateCitation = false
  if (collected.length > 0) {
    const pairs = buildNoteRefreshPairs(collected)
    if (pairs.length > 0) {
      const result = await refreshNoteCitationsWithRequest(pairs, prefs, syncItems)
      didUpdateCitation = result.changed
    }
  }

  const bibliographyChanged = await refreshSectionBibliographyBlocks(targetRange, prefs, syncItems)

  // 分节末尾模式没有合法的注释 story 书目；转换残留一律清掉。
  const deletedNoteBibliography = deleteBibliographyFieldsInNoteStories() > 0
  return didUpdateCitation || bibliographyChanged || deletedNoteBibliography
}

/**
 * 尾注区已有全局书目块时的刷新：整篇一次请求、一个书目块。
 * 主正文残留的书目不动（等用户主动在尾注区插入全局块时再切换模型）。
 */
async function refreshEndnoteGlobal(prefs: Preference, syncItems: boolean): Promise<boolean> {
  const collected = collectAllNoteCitations()
  const pairs = buildNoteRefreshPairs(collected)
  let didUpdateCitation = false
  let respond: RefreshResponseData | null = null
  if (pairs.length > 0) {
    const result = await refreshNoteCitationsWithRequest(pairs, prefs, syncItems)
    didUpdateCitation = result.changed
    respond = result.respond
  }

  let bibliographyChanged = false
  if (collected.length === 0) {
    // 文档里已没有 note 引注：尾注区的旧全局块过期。逐条注释删除，避免跨注释取
    // 连续范围时连中间 note 正文一起删掉。
    bibliographyChanged = deleteBibliographyFieldsInNoteStories(NOTE_TYPE_ENDNOTE) > 0
  }
  else if (!respond) {
    // 请求失败时不能猜：保留尾注区已有块。
    logWarn("Refresh", "Could not get response from /refresh; leaving endnote bibliography untouched.")
  }
  else {
    const endnoteStory = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
    if (endnoteStory && hasBibliographyInEndnoteStory()) {
      bibliographyChanged = await refreshBibliographyInRange(endnoteStory, respond, prefs)
    }
  }

  // 脚注区的书目永远非法（脚注↔尾注转换残留）。
  if (deleteBibliographyFieldsInNoteStories(NOTE_TYPE_FOOTNOTE) > 0) {
    bibliographyChanged = true
  }
  return didUpdateCitation || bibliographyChanged
}

// --- 分节尾注：书目块级 scope 刷新 -----------------------------------------

type BibliographyBlock = {
  range: Wps.Range
  /** 块锚点（标题域结果范围，live range）：scope 按它的当前位置解析。 */
  anchor: Wps.Range
}

/**
 * 刷新范围内每个主正文书目块：每块先解析自己的 strict 章节范围，再单独请求。
 * 块从后往前处理，后面块的编辑不会移动前面块的位置。
 * scope 无法解析时跳过并记录，既不猜、也不删。
 */
async function refreshSectionBibliographyBlocks(
  targetRange: Wps.Range,
  prefs: Preference,
  syncItems: boolean,
): Promise<boolean> {
  const blocks = collectBibliographyBlocksInRange(targetRange)
  let changed = false
  for (let i = blocks.length - 1; i >= 0; i -= 1) {
    if (await refreshOneBibliographyBlock(blocks[i], prefs, syncItems)) {
      changed = true
    }
  }
  return changed
}

async function refreshOneBibliographyBlock(
  block: BibliographyBlock,
  prefs: Preference,
  syncItems: boolean,
): Promise<boolean> {
  const scope = getNoteBibliographyScope(block.anchor.Start)
  if (scope.status === "noChapterBreak") {
    logWarn("Refresh", "Bibliography block skipped: document has no Banyan ChapterBreak to delimit its scope.")
    return false
  }
  if (scope.status === "ambiguousSections") {
    logWarn("Refresh", `Bibliography block skipped: ${scope.sectionCount ?? 0} Word sections with note citations share one ChapterBreak range.`)
    return false
  }
  if (scope.status === "noCitations") {
    // 定界范围内已无引注：旧块过期，删除。
    return deleteExistingBibliography(block.range)
  }

  const contexts = collectNotePairContexts(scope.notePairs)
  if (contexts.length === 0) {
    logWarn("Refresh", "Bibliography block skipped: its scope has no readable citation data.")
    return false
  }

  const respond = await requestRefresh(prefs, contexts, syncItems)
  if (!respond) {
    logWarn("Refresh", "Bibliography block skipped: /refresh failed.")
    return false
  }
  return refreshBibliographyInRange(block.range, respond, prefs)
}

/**
 * 把范围内的书目域分组成块：每个标题域开一个块，块延伸到下一个标题（或范围
 * 末尾）；没有标题时整段算一个块。锚点用 live range，前面块的刷新移动位置后
 * 仍能取到正确位置。
 */
function collectBibliographyBlocksInRange(targetRange: Wps.Range): BibliographyBlock[] {
  const fields = collectBibliographyFieldsInRange(targetRange)
  if (fields.length === 0) {
    return []
  }

  const titleParagraphStarts: number[] = []
  const titleFields: Wps.Field[] = []
  for (const field of fields) {
    const data = readFieldData(field)
    if (!isBibliographyTitle(data)) continue
    titleFields.push(field)
    titleParagraphStarts.push(getParagraphStart(field))
  }

  if (titleFields.length === 0) {
    return [{
      range: targetRange,
      anchor: fields[0].Result.Duplicate,
    }]
  }

  const blocks: BibliographyBlock[] = []
  for (let i = 0; i < titleFields.length; i += 1) {
    const start = titleParagraphStarts[i]
    const end = i + 1 < titleFields.length
      ? titleParagraphStarts[i + 1]
      : targetRange.End
    blocks.push({
      range: duplicateRangeLike(titleFields[i].Result, start, Math.max(start, end)),
      anchor: titleFields[i].Result.Duplicate,
    })
  }
  return blocks
}

function getParagraphStart(field: Wps.Field): number {
  try {
    return field.Result.Paragraphs.Item(1).Range.Start
  }
  catch {
    // 读不到段落时退回域结果起点：块边界仍落在块内。
    return field.Result.Start
  }
}

function collectNotePairContexts(pairs: NoteCitationFieldPair[]): HostCitationContext[] {
  const byId = new Map<string, HostCitationContext>()
  // 与 VBA 的 Dictionary Remove + Add 一致：重复 id 后出现者覆盖并排到最后。
  for (const pair of pairs) {
    const data = readFieldData<NoteCitation>(pair.field)
    if (!isNoteCitation(data)) continue
    const context = buildCitationContext(pair.field, data.source, pair.id, pair.kind)
    if (byId.has(context.id)) byId.delete(context.id)
    byId.set(context.id, context)
  }
  return [...byId.values()]
}

/**
 * Every citation context in the document (in-text first, then all note
 * citations), without issuing a request.
 *
 * Prerequisite for the B1 document item check: the `/document-items` route scans
 * exactly these contexts, using the same `noteType`/`page`/`decisions` rules as
 * refresh. Kept here so the scan and the refresh cannot drift apart.
 */
export function collectDocumentContexts(): HostCitationContext[] {
  const contexts: HostCitationContext[] = []

  for (const pair of collectIntextCitationFieldsInRange(wps.ActiveDocument.Content)) {
    const data = readFieldData<IntextCitation>(pair.field)
    if (!isIntextCitation(data)) continue
    contexts.push(buildCitationContext(pair.field, data.source, pair.id))
  }
  for (const pair of collectAllNoteCitations()) {
    const data = readFieldData<NoteCitation>(pair.field)
    if (!isNoteCitation(data)) continue
    contexts.push(buildCitationContext(pair.field, data.source, pair.id, pair.kind))
  }

  return contexts
}

// --- 引注数据写入 ----------------------------------------------------------

/**
 * 把响应数据写到正文引注。`Field.Data` 是一个整体序列化字符串，没有可原地修补
 * 的局部，因此除文本完全相同（已在调用处跳过）外一律原样落盘；content 比较
 * 只作为渲染门禁。原样落盘还能让下次刷新的文本短路继续命中。
 */
function applyIntextCitationData(
  field: Wps.Field,
  updatedData: IntextCitation,
  currentData: IntextCitation | null,
): boolean {
  const contentChanged = currentData === null
    ? true
    : !fieldContentEquals(currentData, updatedData)
  try {
    field.Data = JSON.stringify(updatedData)
  }
  catch (error) {
    logWarn("Refresh", `Failed to write updated data for citation with id ${updatedData.id}, skipping render.`, error)
    return false
  }
  if (contentChanged) {
    renderStyledFieldWithData(field, applyIntextCitationStyle, updatedData, updatedData.content, "character")
  }
  return true
}

/**
 * 把响应数据写到 note 引注：先比 reference（更短）、再比内容，只有呈现变化时
 * 才重建域与注释；否则仅落数据。`kind` 决定按脚注还是尾注重建与套样式。
 */
function applyNoteCitationData(
  note: NoteHandle,
  field: Wps.Field,
  updatedData: NoteCitation,
  currentData: NoteCitation | null,
  noteType: NoteType,
): boolean {
  let presentationChanged: boolean
  if (currentData === null) {
    presentationChanged = true
  }
  else {
    presentationChanged = !richTextEquals(currentData.reference, updatedData.reference)
    if (!presentationChanged) {
      presentationChanged = !fieldContentEquals(currentData, updatedData)
    }
  }

  if (presentationChanged) {
    const rebuilt = rebuildNoteCitationAtRange(note, field, updatedData, noteType)
    if (!rebuilt) {
      logWarn("Refresh", `Failed to rebuild note citation with id ${updatedData.id}, skipping.`)
      return false
    }
    // 重建 note 会把插入点留在注释里，立即回移到引用之后。
    restoreMainTextAfterNote(rebuilt.note)
    return true
  }

  try {
    field.Data = JSON.stringify(updatedData)
  }
  catch (error) {
    logWarn("Refresh", `Failed to write updated data for note citation with id ${updatedData.id}.`, error)
    return false
  }
  return true
}

export async function refreshAll(syncItems?: boolean): Promise<void> {
  await withBatchUpdate("Banyan Refresh", () => refreshAllInDocument(syncItems))
}

async function refreshAllInDocument(syncItems?: boolean): Promise<void> {
  const endnoteMode = resolveEndnoteMode()
  const prefs = await getRefreshPreference(endnoteMode === "global")
  if (!prefs?.style) {
    return
  }
  const effectiveSyncItems = syncItems ?? prefs.syncItems
  const originalRange = wps.Selection.Range.Duplicate

  // 尾注区全局书目块是单一 note 池 + 单一书目块：不能按章节循环刷（最后一遍会覆盖
  // 前面章节写出的行），一次全局刷新即可。
  if (endnoteMode === "global") {
    await refreshEndnoteGlobal(prefs, effectiveSyncItems)
    restoreSelectionSafely(originalRange)
    return
  }

  // 从文档末尾开始，从后往前逐个刷新章节，避免向前修改导致索引漂移
  const docEnd = wps.ActiveDocument.Content.Duplicate
  docEnd.Collapse(wps.Enum.wdCollapseEnd)
  docEnd.Select()

  let previousRangeKey: string | null = null
  while (true) {
    const toUpdate = getUpdateRange()
    const rangeKey = `${toUpdate.Start}:${toUpdate.End}`
    if (rangeKey === previousRangeKey) {
      logWarn("Refresh", "refreshAll detected repeated update range, aborting to avoid infinite loop.", {
        rangeKey,
        selectionStart: wps.Selection.Range.Start,
        selectionEnd: wps.Selection.Range.End,
      })
      break
    }
    previousRangeKey = rangeKey
    // 已经在批量事务里，直接进范围刷新；模式只解析一次，避免逐章重扫 note 集合。
    await refreshInRange(toUpdate, effectiveSyncItems, endnoteMode)
    const prevBreak = findPreviousChapterBreak()
    if (!prevBreak) {
      break
    }
    moveCaretBeforeField(prevBreak.field)
  }

  // 样式转换可能把书目留在注释 story 里：除全局尾注块外，那里永远不该有书目。
  deleteBibliographyFieldsInNoteStories()

  restoreSelectionSafely(originalRange)
}
