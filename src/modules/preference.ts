import { request, getDocumentId } from "../utils/http"
import type { CitationSource, StyleInfo } from "../typings/style"
import { useI10n } from "../utils/i10n"
import { openDialog } from "../utils/window"
import { findPreviousChapterBreak } from "./chapter-break"

export type StyleOptionValue = string | boolean
export type StyleOptionValues = Record<string, StyleOptionValue>

export type PrefStyle = Pick<StyleInfo, "id" | "title" | "citationType"> & {
  /** Document-wide style options; absent on documents written before they existed. */
  options?: StyleOptionValues
}

/** Style identifier plus the stored options carried by every render request. */
export type StyleBinding = Pick<StyleInfo, "id" | "title"> & {
  options: StyleOptionValues
}

/** The `/style` response also carries the confirmed style's stored options. */
export type StyleDialogResult = Pick<
  StyleInfo,
  "id" | "title" | "citationType"
> & {
  options?: StyleOptionValues
}

/** 注释类型：note 引注使用脚注还是尾注。 */
export type NoteType = "footnote" | "endnote"

/** 全局注释类型偏好；auto 表示由调用方按文档中的实际注释判断。 */
export type NoteTypePreference = "auto" | NoteType

/** 判断一个值是否是合法的注释类型偏好（供 citation 等模块校验外部数据）。 */
export function isNoteTypePreference(value: unknown): value is NoteTypePreference {
  return value === "auto" || value === "footnote" || value === "endnote"
}

/** 旧文档没有 noteType，或存了非法值时按 auto 处理。 */
export function normalizeNoteTypePreference(value: unknown): NoteTypePreference {
  return isNoteTypePreference(value) ? value : "auto"
}

export type GlobalPreference = {
  // 全局：刷新时从 Zotero 客户端同步条目元数据，或仅在插入/编辑引注时同步
  syncItems: boolean
  // 全局：刷新时处理全部章节的域，或只处理当前章节（前后两个章节分隔符之间）
  refreshAll: boolean
  // 全局：note-citation 样式下新建注释使用的类型；auto 表示按文档实际注释判断
  noteType: NoteTypePreference
}

export type ChapterPreference = {
  // 章节级
  style: PrefStyle
  // 章节级：在书目编辑器中手工添加的未被引用的文献
  extraSource?: CitationSource
  // 章节级：书目标题的 Word 样式名，首章必填，后续章节继承
  bibliographyTitleStyle: string
  // 章节级：书目题录的 Word 样式名，首章必填，后续章节继承
  bibliographyEntryStyle: string
}

/** Keep only values a style option can carry; JSON may contain anything. */
export function normalizeStyleOptions(value: unknown): StyleOptionValues {
  if (!value || typeof value !== "object" || Array.isArray(value)) {
    return {}
  }
  const options: StyleOptionValues = {}
  for (const [key, raw] of Object.entries(value)) {
    if (typeof raw === "string" || typeof raw === "boolean") {
      options[key] = raw
    }
  }
  return options
}

/** Request payload for every route that needs to render with the style. */
export function asStyleBinding(style: PrefStyle): StyleBinding {
  return {
    id: style.id,
    title: style.title,
    options: normalizeStyleOptions(style.options),
  }
}

export type Preference =  GlobalPreference & ChapterPreference

const PREFERENCE_MESSAGE_ZH = {
  dialogTitle: "Banyan 设置",
  defaultBibliographyTitleStyle: "文献列表标题",
  defaultBibliographyEntryStyle: "文献列表题录",
}
const PREFERENCE_MESSAGE_EN = {
  dialogTitle: "Banyan Preferences",
  defaultBibliographyTitleStyle: "Bibliography Title",
  defaultBibliographyEntryStyle: "Bibliography Entry",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { preference: PREFERENCE_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { preference: PREFERENCE_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { preference: PREFERENCE_MESSAGE_EN },
})

const PREFERENCE_PROPERTY = "BANYAN_PREF"
const MSO_PROPERTY_TYPE_STRING = 4

const preferenceUrl = import.meta.env.DEV
  ? new URL("/src/ui/preference.html", window.location.href).toString()
  : new URL("ui/preference.html", window.location.href).toString()

export async function onPreferenceEvent(): Promise<void> {
  const pref = await getPreference()
  if (!pref) {
    return
  }
  // 高度接近 Word 版 frmSettings（约 441px），容纳 1.3.0 新增的“注释类型”行。
  openDialog(preferenceUrl, t("preference.dialogTitle"), 520, 440, true)
}

export async function getPreference(): Promise<Preference | null> {
  const pref = getLocalPreference()
  if (pref) {
    return pref
  }
  return createPreference()
}

export function getDocumentPreference(): Preference | null {
  return getPrefFromDocumentProperty()
}

export function getLocalPreference(): Preference | null {
  const partPref = getPrefFromDocumentProperty()
  if (!partPref) {
    return null
  }
  const prevChapterBreak = findPreviousChapterBreak()
  if (!prevChapterBreak) {
    return partPref
  }
  return {
    syncItems: partPref.syncItems,
    refreshAll: partPref.refreshAll,
    // noteType 是全局开关：章节数据不携带它，始终取文档属性中的值。
    noteType: partPref.noteType,
    style: {
      ...prevChapterBreak.data.style,
      options: normalizeStyleOptions(prevChapterBreak.data.style.options),
    },
    extraSource: prevChapterBreak.data.extraSource,
    bibliographyTitleStyle: prevChapterBreak.data.bibliographyTitleStyle,
    bibliographyEntryStyle: prevChapterBreak.data.bibliographyEntryStyle,
  }
}

function getPrefFromDocumentProperty(): Preference | null {
  const props = (wps.ActiveDocument as unknown as { CustomDocumentProperties?: { Item: (n: string) => { Value?: unknown } } }).CustomDocumentProperties
  if (!props) return null
  try {
    const raw = props.Item(PREFERENCE_PROPERTY).Value
    if (typeof raw !== "string") return null
    const parsed = JSON.parse(raw) as Preference
    if (!parsed || !parsed.style) return null
    // Older documents have no options; normalize both missing and malformed values.
    parsed.style.options = normalizeStyleOptions(parsed.style.options)
    // noteType 是全局字段：旧文档没有它，或复制的文档带了非法值时回落到 auto。
    parsed.noteType = normalizeNoteTypePreference(parsed.noteType)
    return parsed
  }
  catch { return null }
}

function saveDocumentProperty(pref: Preference) {
  const doc = wps.ActiveDocument as unknown as {
    CustomDocumentProperties?: { Item: (n: string) => { Value: unknown }; Add: (n: string, link: boolean, type: number, value: string) => unknown }
  }
  const props = doc.CustomDocumentProperties
  if (!props) return
  const value = JSON.stringify({
    ...pref,
    // noteType 是全局字段：任何写入路径都保证它有合法值（缺失或非法时落盘为 auto）。
    noteType: normalizeNoteTypePreference(pref.noteType),
  })
  try { props.Item(PREFERENCE_PROPERTY).Value = value; return }
  catch { /* property does not exist */ }
  try { props.Add(PREFERENCE_PROPERTY, false, MSO_PROPERTY_TYPE_STRING, value) }
  catch { /* host may expose a restricted property collection */ }
}

export async function savePreference(pref: Preference) {
  const previousChapterBreak = findPreviousChapterBreak()
  const documentPref = getDocumentPreference()
  if (previousChapterBreak) {
    saveDocumentProperty({
      ...(documentPref ?? pref),
      syncItems: pref.syncItems,
      refreshAll: pref.refreshAll,
      // 全局字段随文档属性保存；下面的章节域数据刻意不写 noteType。
      noteType: normalizeNoteTypePreference(pref.noteType),
    })
    previousChapterBreak.field.Data = JSON.stringify({
      ...previousChapterBreak.data,
      style: pref.style,
      // extraSource 未显式提供（例如设置对话框）时保留已有值，避免误清除手动添加的文献
      extraSource: pref.extraSource ?? previousChapterBreak.data.extraSource,
      bibliographyTitleStyle: pref.bibliographyTitleStyle,
      bibliographyEntryStyle: pref.bibliographyEntryStyle,
    })
  }
  else {
    saveDocumentProperty({
      ...(documentPref ?? pref),
      syncItems: pref.syncItems,
      refreshAll: pref.refreshAll,
      noteType: normalizeNoteTypePreference(pref.noteType),
      style: pref.style,
      extraSource: pref.extraSource ?? documentPref?.extraSource,
      bibliographyTitleStyle: pref.bibliographyTitleStyle,
      bibliographyEntryStyle: pref.bibliographyEntryStyle,
    })
  }
}

export function removePreferencePart() {
  const props = (wps.ActiveDocument as unknown as { CustomDocumentProperties?: { Item: (n: string) => { Delete?: () => void } } }).CustomDocumentProperties
  try {
    props?.Item(PREFERENCE_PROPERTY).Delete?.()
  }
  catch {
    /* absent */
  }
}

async function createPreference(): Promise<Preference | null> {
  const style = (await request("style", {
    documentId: getDocumentId(),
  })) as StyleDialogResult | null
  if (!style) {
    return null
  }
  const pref: Preference = {
    syncItems: true,
    refreshAll: true,
    // 新建偏好时注释类型默认为自动：由调用方按文档实际注释判断。
    noteType: "auto",
    style: {
      id: style.id,
      title: style.title,
      citationType: style.citationType,
      options: normalizeStyleOptions(style.options),
    },
    bibliographyTitleStyle: t("preference.defaultBibliographyTitleStyle"),
    bibliographyEntryStyle: t("preference.defaultBibliographyEntryStyle"),
  }
  saveDocumentProperty(pref)
  return pref
}
