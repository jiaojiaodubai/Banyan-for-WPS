import { getDocumentId, describeRequestError, isRequestError, request } from "../utils/http"
import { getConfig } from "../utils/config"
import { useI10n } from "../utils/i10n"
import { logError } from "../utils/log"
import {
  asStyleBinding,
  getPreference,
  normalizeNoteTypePreference,
  normalizeStyleOptions,
  savePreference,
  type NoteTypePreference,
  type Preference,
  type StyleDialogResult,
} from "../modules/preference"
import { describeRefreshReport, refreshForStyleChange } from "../modules/refresh"
import { applyChapterBibliographyStyles } from "../modules/bibliography"
import "./components/banyan-checkbox"
import type { BanyanCheckboxElement } from "./components/banyan-checkbox"

type ThemeMode = "light" | "dark"

const THEME_SYNC_CHANNEL_NAME = "banyan-theme-sync"

const LABELS_ZH = {
  global: "全局设置",
  section: "章节设置",
  syncItems: "刷新时同步条目元数据",
  refreshAll: "刷新全部章节（否则仅当前章节）",
  noteType: "注释类型",
  noteTypeAuto: "自动",
  noteTypeFootnote: "脚注",
  noteTypeEndnote: "尾注",
  style: "引注样式（Banyan 样式）",
  styleUnset: "未选择样式",
  fetchStyle: "选择...",
  fetchingStyle: "请求中...",
  bibTitleStyle: "文献列表标题（Word样式）",
  bibTitleStylePlaceholder: "输入Word样式名称",
  bibEntryStyle: "文献列表题录（Word样式）",
  bibEntryStylePlaceholder: "输入Word样式名称",
  defaultBibliographyTitleStyle: "文献列表标题",
  defaultBibliographyEntryStyle: "文献列表题录",
  clear: "清除",
  ok: "确定",
  cancel: "取消",
  saveError: "保存设置失败：{message}",
  loadError: "读取设置失败：{message}",
  styleError: "获取样式失败：{message}",
  refreshFailed: "样式已保存，但刷新文档失败：{message}",
  noteTypeChanged:
    "注释类型已切换。Banyan 不会自动转换已有注释；请在 WPS 中使用“转换至尾注/转换至脚注”完成转换，然后刷新文档。",
}

const LABELS_EN = {
  global: "Global",
  section: "Section",
  syncItems: "Sync item metadata when refreshing citations",
  refreshAll: "Refresh all chapters (otherwise current chapter only)",
  noteType: "Note type",
  noteTypeAuto: "Auto",
  noteTypeFootnote: "Footnote",
  noteTypeEndnote: "Endnote",
  style: "Banyan style",
  styleUnset: "No style selected",
  fetchStyle: "Choose...",
  fetchingStyle: "Loading...",
  bibTitleStyle: "Bibliography title (Word style)",
  bibTitleStylePlaceholder: "Enter Word style name",
  bibEntryStyle: "Bibliography entry (Word style)",
  bibEntryStylePlaceholder: "Enter Word style name",
  defaultBibliographyTitleStyle: "Bibliography Title",
  defaultBibliographyEntryStyle: "Bibliography Entry",
  clear: "Clear",
  ok: "OK",
  cancel: "Cancel",
  saveError: "Failed to save preference: {message}",
  loadError: "Failed to load preference: {message}",
  styleError: "Failed to fetch style: {message}",
  refreshFailed: "The style was saved, but refreshing the document failed: {message}",
  noteTypeChanged:
    "The note type changed. Banyan does not convert existing notes automatically; use WPS's Convert to Endnote/Footnote command, then refresh the document.",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { preferenceUi: LABELS_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { preferenceUi: LABELS_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { preferenceUi: LABELS_EN },
})

function createDefaultState(): Preference {
  return {
    syncItems: true,
    refreshAll: true,
    noteType: "auto",
    style: { id: "", title: "", citationType: "intext-citation", options: {} },
    bibliographyTitleStyle: t("preferenceUi.defaultBibliographyTitleStyle"),
    bibliographyEntryStyle: t("preferenceUi.defaultBibliographyEntryStyle"),
  }
}

const state: Preference = {
  syncItems: true,
  refreshAll: true,
  noteType: "auto",
  style: { id: "", title: "", citationType: "intext-citation", options: {} },
  bibliographyTitleStyle: "",
  bibliographyEntryStyle: "",
}

function resetStateToDefaults(): void {
  const defaultState = createDefaultState()
  state.syncItems = defaultState.syncItems
  state.refreshAll = defaultState.refreshAll
  state.noteType = defaultState.noteType
  state.style = defaultState.style
  state.extraSource = undefined
  state.bibliographyTitleStyle = defaultState.bibliographyTitleStyle
  state.bibliographyEntryStyle = defaultState.bibliographyEntryStyle
}

type OptionKey = "syncItems" | "refreshAll"

let currentThemeMode: ThemeMode | null = null
let themeChannel: BroadcastChannel | null = null
let initialStyle: Preference["style"] | undefined
// 打开对话框时的注释类型：保存时据此判断是否需要提示用户转换已有注释。
let initialNoteType: NoteTypePreference = "auto"
// 章节 Word 样式名的初始值：保存时只有真的改名了才需要重新套用。
let initialBibliographyStyles: { title: string; entry: string } | null = null

let nodes!: {
  global: HTMLHeadingElement
  section: HTMLHeadingElement
  noteTypeLabel: HTMLDivElement
  noteType: HTMLSelectElement
  styleLabel: HTMLDivElement
  styleTitle: HTMLInputElement
  fetchStyleBtn: HTMLButtonElement
  bibTitleStyleLabel: HTMLDivElement
  bibTitleStyle: HTMLInputElement
  clearBibTitleStyleBtn: HTMLButtonElement
  bibEntryStyleLabel: HTMLDivElement
  bibEntryStyle: HTMLInputElement
  clearBibEntryStyleBtn: HTMLButtonElement
  okBtn: HTMLButtonElement
  cancelBtn: HTMLButtonElement
}

let optionNodes!: Record<OptionKey, BanyanCheckboxElement>

function initializeNodes() {
  nodes = {
    global: document.getElementById("global-title") as HTMLHeadingElement,
    section: document.getElementById("chapter-title") as HTMLHeadingElement,
    noteTypeLabel: document.getElementById("note-type-label") as HTMLDivElement,
    noteType: document.getElementById("note-type") as HTMLSelectElement,
    styleLabel: document.getElementById("style-label") as HTMLDivElement,
    styleTitle: document.getElementById("style-title") as HTMLInputElement,
    fetchStyleBtn: document.getElementById("fetch-style-btn") as HTMLButtonElement,
    bibTitleStyleLabel: document.getElementById("bib-title-style-label") as HTMLDivElement,
    bibTitleStyle: document.getElementById("bib-title-style") as HTMLInputElement,
    clearBibTitleStyleBtn: document.getElementById("clear-bib-title-style-btn") as HTMLButtonElement,
    bibEntryStyleLabel: document.getElementById("bib-entry-style-label") as HTMLDivElement,
    bibEntryStyle: document.getElementById("bib-entry-style") as HTMLInputElement,
    clearBibEntryStyleBtn: document.getElementById("clear-bib-entry-style-btn") as HTMLButtonElement,
    okBtn: document.getElementById("ok-btn") as HTMLButtonElement,
    cancelBtn: document.getElementById("cancel-btn") as HTMLButtonElement,
  }

  optionNodes = {
    syncItems: document.getElementById("syncItems") as BanyanCheckboxElement,
    refreshAll: document.getElementById("refreshAll") as BanyanCheckboxElement,
  }
}

function getErrorMessage(error: unknown): string {
  if (error instanceof Error) {
    return error.message
  }
  return String(error)
}

/** Request failures map to a readable code-based message (e.g. http_409 = busy). */
function describeError(error: unknown): string {
  return isRequestError(error) ? describeRequestError(error) : getErrorMessage(error)
}

function cloneStyle(style: Preference["style"] | undefined): Preference["style"] | undefined {
  return style
    ? { ...style, options: { ...normalizeStyleOptions(style.options) } }
    : undefined
}

function readThemeMode(): ThemeMode {
  const stored = getConfig("ribbon_theme_mode", "light")
  return stored === "dark" ? "dark" : "light"
}

function applyThemeMode(mode: ThemeMode): void {
  if (currentThemeMode === mode) {
    return
  }
  currentThemeMode = mode
  document.body.dataset.theme = mode
}

function syncThemeMode(): void {
  applyThemeMode(readThemeMode())
}

function parseThemeMode(payload: unknown): ThemeMode | null {
  if (typeof payload !== "string") {
    return null
  }
  try {
    const parsed = JSON.parse(payload) as { mode?: unknown }
    return parsed.mode === "dark" || parsed.mode === "light"
      ? parsed.mode
      : null
  }
  catch {
    return null
  }
}

function setupThemeSync(): void {
  syncThemeMode()

  try {
    themeChannel = new BroadcastChannel(THEME_SYNC_CHANNEL_NAME)
    themeChannel.addEventListener("message", (event) => {
      const mode = parseThemeMode(event.data)
      if (mode) {
        applyThemeMode(mode)
      }
    })
  }
  catch {
    themeChannel = null
  }
}

function disposeThemeSync(): void {
  if (themeChannel) {
    themeChannel.close()
    themeChannel = null
  }
}

function renderLabels() {
  nodes.global.textContent = t("preferenceUi.global")
  nodes.section.textContent = t("preferenceUi.section")
  optionNodes.syncItems.label = t("preferenceUi.syncItems")
  optionNodes.refreshAll.label = t("preferenceUi.refreshAll")
  nodes.noteTypeLabel.textContent = t("preferenceUi.noteType")
  nodes.styleLabel.textContent = t("preferenceUi.style")
  nodes.fetchStyleBtn.textContent = t("preferenceUi.fetchStyle")
  nodes.bibTitleStyleLabel.textContent = t("preferenceUi.bibTitleStyle")
  nodes.bibTitleStyle.placeholder = t("preferenceUi.bibTitleStylePlaceholder")
  nodes.clearBibTitleStyleBtn.textContent = t("preferenceUi.clear")
  nodes.bibEntryStyleLabel.textContent = t("preferenceUi.bibEntryStyle")
  nodes.bibEntryStyle.placeholder = t("preferenceUi.bibEntryStylePlaceholder")
  nodes.clearBibEntryStyleBtn.textContent = t("preferenceUi.clear")
  nodes.okBtn.textContent = t("preferenceUi.ok")
  nodes.cancelBtn.textContent = t("preferenceUi.cancel")
}

function populateNoteTypeOptions(): void {
  const options: Array<{ value: NoteTypePreference; label: string }> = [
    { value: "auto", label: t("preferenceUi.noteTypeAuto") },
    { value: "footnote", label: t("preferenceUi.noteTypeFootnote") },
    { value: "endnote", label: t("preferenceUi.noteTypeEndnote") },
  ]
  for (const option of options) {
    const item = document.createElement("option")
    item.value = option.value
    item.textContent = option.label
    nodes.noteType.appendChild(item)
  }
}

function renderState() {
  optionNodes.syncItems.checked = state.syncItems
  optionNodes.refreshAll.checked = state.refreshAll
  nodes.noteType.value = state.noteType
  updateNoteTypeControls()
  nodes.styleTitle.value = state.style?.title ?? ""
  nodes.styleTitle.placeholder = t("preferenceUi.styleUnset")
  nodes.bibTitleStyle.value = state.bibliographyTitleStyle
  nodes.bibEntryStyle.value = state.bibliographyEntryStyle
}

// 注释类型只对 note 引注有意义：与 Word 的 frmSettings 一致，非 note-citation 样式下禁用。
function updateNoteTypeControls(): void {
  const enabled = state.style?.citationType === "note-citation"
  nodes.noteType.disabled = !enabled
  nodes.noteTypeLabel.classList.toggle("is-disabled", !enabled)
}

function bindOptionEvents() {
  optionNodes.syncItems.addEventListener("change", () => {
    state.syncItems = optionNodes.syncItems.checked
  })
  optionNodes.refreshAll.addEventListener("change", () => {
    state.refreshAll = optionNodes.refreshAll.checked
  })
  nodes.noteType.addEventListener("change", () => {
    state.noteType = normalizeNoteTypePreference(nodes.noteType.value)
  })
}

async function loadPreference() {
  try {
    const pref = await getPreference()
    if (!pref) {
      renderState()
      return
    }

    initialStyle = cloneStyle(pref.style)
    initialNoteType = normalizeNoteTypePreference(pref.noteType)
    initialBibliographyStyles = {
      title: pref.bibliographyTitleStyle,
      entry: pref.bibliographyEntryStyle,
    }

    state.syncItems = pref.syncItems
    state.refreshAll = pref.refreshAll
    state.noteType = initialNoteType
    state.style = pref.style
    state.bibliographyTitleStyle = pref.bibliographyTitleStyle
    state.bibliographyEntryStyle = pref.bibliographyEntryStyle
    renderState()
  }
  catch (error) {
    renderState()
    logError("PreferenceUI", "Failed to load preference.", error)
    alert(t("preferenceUi.loadError", { message: describeError(error) }))
  }
}

async function fetchStyle() {
  const originalText = nodes.fetchStyleBtn.textContent
  nodes.fetchStyleBtn.disabled = true
  nodes.fetchStyleBtn.textContent = t("preferenceUi.fetchingStyle")
  try {
    // The request type is owned by the backend contract; the current options
    // ride along as an extra field and are echoed by the dialog.
    const styleRequest = state.style?.id
      ? {
          documentId: getDocumentId(),
          ...asStyleBinding(state.style),
        }
      : { documentId: getDocumentId() }
    const style = (await request("style", styleRequest)) as StyleDialogResult | null
    if (style) {
      state.style = {
        id: style.id,
        title: style.title,
        citationType: style.citationType,
        options: normalizeStyleOptions(style.options),
      }
      renderState()
    }
  }
  catch (error) {
    alert(t("preferenceUi.styleError", { message: describeError(error) }))
  }
  finally {
    nodes.fetchStyleBtn.disabled = false
    nodes.fetchStyleBtn.textContent = originalText || t("preferenceUi.fetchStyle")
  }
}

async function saveAndClose() {
  try {
    state.syncItems = optionNodes.syncItems.checked
    state.refreshAll = optionNodes.refreshAll.checked
    state.noteType = normalizeNoteTypePreference(nodes.noteType.value)
    state.bibliographyTitleStyle = nodes.bibTitleStyle.value.trim()
    state.bibliographyEntryStyle = nodes.bibEntryStyle.value.trim()
    const previousStyle = cloneStyle(initialStyle)
    const bibliographyStylesChanged = initialBibliographyStyles !== null
      && (initialBibliographyStyles.title !== state.bibliographyTitleStyle
        || initialBibliographyStyles.entry !== state.bibliographyEntryStyle)
    savePreference(state)
    // noteType 是全局偏好，只影响后续新建的注释，不触发文档重排；样式变化才刷新。
    const refreshResult = await refreshForStyleChange(previousStyle, state.style)
    if (refreshResult.report.failedRequests > 0) {
      // 失败留在设置页里可见：不关闭对话框，用户再次点“确定”即可重试刷新。
      alert(t("preferenceUi.refreshFailed", {
        message: describeRefreshReport(refreshResult.report),
      }))
      return
    }
    if (bibliographyStylesChanged) {
      // 只是改名：把新样式名套到当前章节的书目域即可，不需要重渲染内容。
      await applyChapterBibliographyStyles(state)
    }
    if (state.noteType !== initialNoteType) {
      // 在关闭前的对话框内提示。若放到关闭后由主窗口弹框，会额外阻塞主窗口（VBA 的做法）。
      alert(t("preferenceUi.noteTypeChanged"))
    }
    disposeThemeSync()
    window.close()
  }
  catch (error) {
    alert(t("preferenceUi.saveError", { message: describeError(error) }))
  }
}

function bindEvents() {
  nodes.fetchStyleBtn.addEventListener("click", () => {
    void fetchStyle()
  })
  nodes.clearBibTitleStyleBtn.addEventListener("click", () => {
    nodes.bibTitleStyle.value = ""
  })
  nodes.clearBibEntryStyleBtn.addEventListener("click", () => {
    nodes.bibEntryStyle.value = ""
  })
  nodes.okBtn.addEventListener("click", () => {
    void saveAndClose()
  })
  nodes.cancelBtn.addEventListener("click", () => {
    disposeThemeSync()
    window.close()
  })
}

function initialize() {
  initializeNodes()
  setupThemeSync()
  resetStateToDefaults()
  renderLabels()
  populateNoteTypeOptions()
  renderState()
  bindOptionEvents()
  bindEvents()
  scheduleLoadPreference()
}

function scheduleLoadPreference(): void {
  const load = () => {
    void loadPreference()
  }

  if (typeof window.requestAnimationFrame === "function") {
    window.requestAnimationFrame(() => {
      setTimeout(load, 0)
    })
    return
  }

  setTimeout(load, 0)
}

if (document.readyState === "loading") {
  document.addEventListener("DOMContentLoaded", initialize)
}
else {
  initialize()
}
