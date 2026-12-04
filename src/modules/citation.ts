import { describeRequestError, getDocumentId, isRequestError, request } from "../utils/http"
import { withPreservedDecisions } from "../utils/decisions"
import { useI10n } from "../utils/i10n"
import { logError } from "../utils/log"
import { withProgress } from "../utils/progress"
import {
  asStyleBinding,
  getPreference,
  normalizeNoteTypePreference,
  type NoteTypePreference,
  type PrefStyle,
} from "./preference"
import {
  NOTE_TYPE_ENDNOTE,
  createEmptyCitationSource,
  createIntextCitationAtRange,
  createNoteCitationAtRange,
  createPlaceholderIntextCitationData,
  createPlaceholderNoteCitationData,
  findNoteCitationInNote,
  isIntextCitation,
  isNoteCitation,
  moveCaretToPosition,
  noteTypeForNewNote,
  noteTypeFromStoryType,
  readFieldData,
  removeFieldSafely,
  removeNoteSafely,
  type FieldAndData,
  type NoteCitationFieldPair,
  type NoteHandle,
  type NoteType,
} from "../utils/field"
import { IntextCitation, NoteCitation } from "../typings/style"
import { refresh, refreshAll, runRefreshAction } from "./refresh"
import { notifyTaskpaneCitationsRefreshed } from "./taskpane"

const CITATION_MESSAGE_ZH = {
  notInMainText: "引注只能插入在主文档正文中。",
  cannotAddInNote:
    "不能在脚注或尾注中新建引注，请在主文档正文中插入；要编辑已有引注，请把光标放在 Banyan 创建的引注上。",
  notBanyanIntextCitation: "请选择Banyan创建的引注。",
  notBanyanNoteCitation: "请选择Banyan创建的注释引注。",
  noStyle: "请先在设置中选择引用样式。",
  error: "操作引注时发生错误：{message}",
  progressReason: "正在处理引注...",
}
const CITATION_MESSAGE_EN = {
  notInMainText:
    "Citations can only be inserted into the main text of the document.",
  cannotAddInNote:
    "A new citation cannot be inserted inside a footnote or endnote. Please insert it in the main text; to edit an existing citation, place the cursor on a Banyan citation.",
  notBanyanIntextCitation: "Please select a Banyan created citation.",
  notBanyanNoteCitation: "Please select a Banyan created note citation.",
  noStyle: "Please set citation style in Preferences first.",
  error: "An error occurred while handling the citation: {message}",
  progressReason: "Processing citation...",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { citation: CITATION_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { citation: CITATION_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { citation: CITATION_MESSAGE_EN },
})

/** 脚注 / 尾注集合的最小交集（`Range`、`Selection` 与文档集合都可赋值给它）。 */
type NoteCollection = {
  readonly Count: number
  Item: (index: number) => NoteHandle
}

/** 光标附近的 note 引注查找结果。 */
type SelectedNoteCitation = {
  fd: FieldAndData<NoteCitation> | null
  /** 光标落在某个 note 上，但该 note 里没有可用的 Banyan 引注（用于提示不要重复插入）。 */
  noteAtCaret: boolean
}

export function insertIntextCitation(range: Wps.Range, data: IntextCitation): Wps.Field {
  return createIntextCitationAtRange(range, data)
}

export function insertNoteCitation(range: Wps.Range, data: NoteCitation, noteType: NoteType): {
  note: NoteHandle,
  field: Wps.Field,
} {
  return createNoteCitationAtRange(range, data, noteType)
}

export async function onCitationEvent() {
  // 一个用户动作只提示一次：插入阶段的请求错误由这里兜底，自动刷新阶段的
  // 失败由 runRefreshAction 聚合后提示。
  try {
    const storyType = wps.Selection.StoryType
    const isMainText = storyType === wps.Enum.wdMainTextStory
    // 注释 story 的类型；其他 story（页眉、文本框等）一律不能操作引注。
    const noteStoryType = noteTypeFromStoryType(storyType)
    if (!isMainText && noteStoryType === null) {
      alert(t("citation.notInMainText"))
      return
    }

    const pref = await getPreference()
    if (!pref) {
      alert(t("citation.noStyle"))
      return
    }

    // 插入脚注/尾注引注后要回移到的正文位置。
    let updated = false
    let caretAfterNoteReference: number | null = null
    switch (pref.style.citationType) {
      case "intext-citation": {
        // in-text 引注保持现有行为：只允许在主文档正文中插入/编辑。
        if (!isMainText) {
          alert(t("citation.notInMainText"))
          return
        }
        updated = await handleIntextCitation(wps.Selection.Range.Duplicate, pref.style)
        break
      }
      case "note-citation": {
        if (isMainText) {
          const range = wps.Selection.Range.Duplicate
          const result = await handleNoteCitationInMainText(range, pref.style, pref.noteType)
          updated = result.updated
          caretAfterNoteReference = result.caretAfterNoteReference
        }
        else if (noteStoryType !== null) {
          // 注释 story 内只允许编辑已有引注，不能新建注释。
          updated = await handleNoteCitationInNoteStory(noteStoryType, pref.style)
        }
        else {
          alert(t("citation.notInMainText"))
          return
        }
        break
      }
      default: {
        alert(t("citation.noStyle"))
        return
      }
    }

    if (!updated) {
      return
    }

    await runRefreshAction(async () => withProgress(t("citation.progressReason"), async () => {
      if (pref.refreshAll) {
        await refreshAll()
      }
      else {
        await refresh()
      }
      notifyTaskpaneCitationsRefreshed()
    }))

    // 刷新可能重建脚注/尾注再次挪动插入点，故回移放在刷新之后。
    if (caretAfterNoteReference !== null) {
      moveCaretToPosition(caretAfterNoteReference)
    }
  }
  catch (error) {
    if (isRequestError(error)) {
      alert(describeRequestError(error))
      logError("Citation", "Citation request failed.", error.detail)
      return
    }
    logError("Citation", "Failed to handle the citation event.", error)
    alert(t("citation.error", { message: error instanceof Error ? error.message : String(error) }))
  }
}

// --- in-text 引注 ---

async function handleIntextCitation(
  range: Wps.Range,
  style: PrefStyle
): Promise<boolean> {
  const caret = range.End
  const paragraph = range.Paragraphs.Last.Range.Duplicate
  for (let i = 1; i <= paragraph.Fields.Count; i += 1) {
    const field = paragraph.Fields.Item(i)
    if (field.Type !== wps.Enum.wdFieldAddin) {
      continue
    }
    const inField = field.Result.Start <= caret && field.Result.End >= caret
    if (!inField) {
      continue
    }
    const data = readFieldData(field)
    if (isIntextCitation(data)) {
      return editIntextCitation({ field, data }, style)
    }
    alert(t("citation.notBanyanIntextCitation"))
    return false
  }
  return addIntextCitation(range, style)
}

async function addIntextCitation(
  range: Wps.Range,
  style: PrefStyle
): Promise<boolean> {
  const id = crypto.randomUUID()
  const data = createPlaceholderIntextCitationData(id, createEmptyCitationSource())
  const field = insertIntextCitation(range, data)

  try {
    const source = await request("citation", {
      documentId: getDocumentId(),
      style: asStyleBinding(style),
    })
    if (!source) {
      removeFieldSafely(field)
      return false
    }
    // `/citation` 只回引用信息：保留宿主私有 decisions，否则编辑引注会丢掉
    // “忽略/已处理”的文档条目决策。
    data.source = withPreservedDecisions(source, data.source)
    field.Data = JSON.stringify(data)
    return true
  }
  catch (error) {
    removeFieldSafely(field)
    throw error
  }
}

async function editIntextCitation(
  fd: FieldAndData<IntextCitation>,
  style: PrefStyle
): Promise<boolean> {
  const { field, data } = fd
  const newSource = await request("citation", {
    documentId: getDocumentId(),
    style: asStyleBinding(style),
    source: data.source,
  })
  if (!newSource) return false
  data.source = withPreservedDecisions(newSource, data.source)
  field.Data = JSON.stringify(data)
  return true
}

// --- note 引注 ---

/**
 * 主文档正文里的 note 引注：光标落在正文的 note 引用标记上时编辑已有引注，否则
 * 新建一条 note（脚注或尾注种类由偏好决定）。两种注释的引用标记都在正文 story。
 */
async function handleNoteCitationInMainText(
  range: Wps.Range,
  style: PrefStyle,
  noteTypePreference: NoteTypePreference,
): Promise<{ updated: boolean, caretAfterNoteReference: number | null }> {
  const caret = range.End
  const paragraph = range.Paragraphs.Last.Range.Duplicate
  const selected = findSelectedNoteCitationInMainText(paragraph, caret)
  if (selected.fd) {
    return {
      updated: await editNoteCitation(selected.fd, style),
      caretAfterNoteReference: null,
    }
  }
  if (selected.noteAtCaret) {
    alert(t("citation.notBanyanNoteCitation"))
    return { updated: false, caretAfterNoteReference: null }
  }

  const noteType = noteTypeForNewNote(normalizeNoteTypePreference(noteTypePreference))
  const note = await addNoteCitation(range, style, noteType)
  return {
    updated: note !== null,
    // 取引用末尾：插入点会落在注释 story，刷新后需要回移。
    caretAfterNoteReference: note ? note.Reference.End : null,
  }
}

/**
 * 注释 story 里的 note 引注：只允许编辑光标所在注释里的 Banyan 引注。
 * 注释正文不能承载新的引用标记，因此这里不提供新建路径。
 */
async function handleNoteCitationInNoteStory(
  noteType: NoteType,
  style: PrefStyle,
): Promise<boolean> {
  const fd = findSelectedNoteCitationInNoteStory(noteType)
  if (fd) {
    return editNoteCitation(fd, style)
  }
  alert(t("citation.cannotAddInNote"))
  return false
}

async function addNoteCitation(
  range: Wps.Range,
  style: PrefStyle,
  noteType: NoteType,
): Promise<NoteHandle | null> {
  const id = crypto.randomUUID()
  const data = createPlaceholderNoteCitationData(id, createEmptyCitationSource())
  const { note, field } = insertNoteCitation(range, data, noteType)

  try {
    const source = await request("citation", {
      documentId: getDocumentId(),
      style: asStyleBinding(style),
    })
    if (!source) {
      removeNoteSafely(note)
      return null
    }
    data.source = withPreservedDecisions(source, data.source)
    field.Data = JSON.stringify(data)
    return note
  }
  catch (error) {
    removeNoteSafely(note)
    throw error
  }
}

/**
 * 编辑 note 引注：只更新域数据并触发刷新。引用标记文本变化时由刷新路径负责重建
 * 注释（WPS 不能原地改 Reference），引注 id（UUID）保持不变。
 */
async function editNoteCitation(
  fd: FieldAndData<NoteCitation>,
  style: PrefStyle
): Promise<boolean> {
  const { field, data } = fd
  const newSource = await request("citation", {
    documentId: getDocumentId(),
    style: asStyleBinding(style),
    source: data.source,
  })
  if (!newSource) return false
  data.source = withPreservedDecisions(newSource, data.source)
  field.Data = JSON.stringify(data)
  return true
}

// --- 光标定位 ---

/** 正文路径：note 引用标记与光标同处主文档正文 story，坐标可直接比较。 */
function findSelectedNoteCitationInMainText(
  paragraph: Wps.Range,
  caret: number,
): SelectedNoteCitation {
  const footnotes = findSelectedNoteCitationInCollectionSafely(
    () => paragraph.Footnotes,
    caret,
    "reference",
  )
  if (footnotes) {
    return footnotes
  }
  // 旧版 WPS 可能没有 Endnotes API：访问失败时按“正文里没有 note 引用”处理，
  // 不影响脚注与正文引注的既有流程。
  return findSelectedNoteCitationInCollectionSafely(
    () => paragraph.Endnotes,
    caret,
    "reference",
  ) ?? { fd: null, noteAtCaret: false }
}

/**
 * 注释 story 路径：光标坐标是 story 内坐标，只能与同类注释的 `note.Range` 比较。
 *
 * 优先用 range-scoped 的 `Selection.Footnotes` / `Selection.Endnotes`（光标在注释
 * 正文时只含当前注释）；个别宿主版本可能返回空集合，再退回文档集合按同 story 坐标定位。
 */
function findSelectedNoteCitationInNoteStory(
  noteType: NoteType,
): FieldAndData<NoteCitation> | null {
  const caret = wps.Selection.Range.End
  const selected = findSelectedNoteCitationInCollectionSafely(
    () => noteType === NOTE_TYPE_ENDNOTE
      ? wps.Selection.Endnotes
      : wps.Selection.Footnotes,
    caret,
    "range",
  )
  if (selected) {
    return selected.fd
  }

  const documentSelected = findSelectedNoteCitationInCollectionSafely(
    () => noteType === NOTE_TYPE_ENDNOTE
      ? wps.ActiveDocument.Endnotes
      : wps.ActiveDocument.Footnotes,
    caret,
    "range",
  )
  return documentSelected?.fd ?? null
}

/** 注释集合的访问本身也可能在旧宿主上失败（缺 API），统一降级为“没找到”。 */
function findSelectedNoteCitationInCollectionSafely(
  getNotes: () => NoteCollection,
  caret: number,
  anchor: "reference" | "range",
): SelectedNoteCitation | null {
  try {
    return findSelectedNoteCitationInCollection(getNotes(), caret, anchor)
  }
  catch {
    return null
  }
}

/**
 * 在注释集合里找光标所在的 note。`anchor` 决定用哪个范围与光标比较：
 * 主正文路径用 `Reference`，注释 story 内用 `Range`。
 */
function findSelectedNoteCitationInCollection(
  notes: NoteCollection,
  caret: number,
  anchor: "reference" | "range",
): SelectedNoteCitation | null {
  const count = notes.Count
  for (let i = 1; i <= count; i += 1) {
    let note: NoteHandle
    try {
      note = notes.Item(i)
    }
    catch {
      continue
    }
    if (!note) {
      continue
    }

    let noteRange: Wps.Range
    try {
      noteRange = anchor === "reference" ? note.Reference : note.Range
    }
    catch {
      continue
    }
    if (noteRange.Start > caret || noteRange.End < caret) {
      continue
    }

    const pair = findNoteCitationInNote(note)
    return {
      fd: pair ? toNoteCitationFieldData(pair) : null,
      noteAtCaret: true,
    }
  }
  return null
}

function toNoteCitationFieldData(pair: NoteCitationFieldPair): FieldAndData<NoteCitation> | null {
  const data = readFieldData<NoteCitation>(pair.field)
  return isNoteCitation(data) ? { field: pair.field, data } : null
}
