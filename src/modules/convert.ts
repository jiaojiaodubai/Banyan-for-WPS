import type { ConvertFieldInput, ConvertResponseData } from "../typings/http"
import type { IntextCitation, NoteCitation } from "../typings/style"
import {
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  applyNoteCitationStyleForType,
  citationFieldCode,
  createIntextCitationAtRange,
  duplicateRangeLike,
  isIntextCitation,
  isNoteCitation,
  noteTypeFromNote,
  removeFieldSafely,
  renderStyledFieldWithData,
  type NoteHandle,
  type NoteType,
} from "../utils/field"
import { getDocumentId, request } from "../utils/http"
import { useI10n } from "../utils/i10n"
import { logError, logWarn } from "../utils/log"
import { withProgress } from "../utils/progress"
import { getLocalPreference, savePreference } from "./preference"
import { notifyTaskpaneCitationsRefreshed } from "./taskpane"

type CitationType = "intext-citation" | "note-citation"

type ZoteroFieldTarget = {
  field: Wps.Field
  fieldCode: string
  fieldId: string
}

type ZoteroNoteFieldTarget = ZoteroFieldTarget & {
  note: NoteHandle
  /** note 实际所在的宿主集合（脚注 / 尾注），决定套用的注释正文样式。 */
  noteType: NoteType
}

type ZoteroNoteCollection = {
  readonly Count: number
  Item: (index: number) => NoteHandle
}

type CustomDocumentProperty = {
  Name?: unknown
  Value?: unknown
}

type CustomDocumentProperties = {
  Count?: unknown
  Item: (indexOrName: number | string) => CustomDocumentProperty
}

type DocumentVariables = {
  Count?: unknown
  Item: (indexOrName: number | string) => {
    Name?: unknown
    Value?: unknown
  }
}

const ZOTERO_PREF_PROPERTY = "ZOTERO_PREF"
const ZOTERO_CITATION_CODE_PREFIX_PATTERNS = [
  /^(?:ADDIN\s+)?(?:ZOTERO_)?ITEM\s+CSL_CITATION\s+/i,
  /^(?:ADDIN\s+)?CSL_CITATION\s+/i,
]
const ZOTERO_NOTE_FOOTNOTE = 1
const ZOTERO_NOTE_ENDNOTE = 2

const CONVERT_MESSAGE_ZH = {
  progressReason: "正在转换 Zotero 域...",
  noDocumentPreference:
    "未检测到 Zotero 文档偏好，无法判断当前文档是正文引注还是脚注引注。",
  noFieldsFound: "未检测到可转换的 Zotero 引注域。",
  invalidResponse: "后端没有返回可用的转换结果。",
  error: "转换 Zotero 域时发生错误：{message}",
}

const CONVERT_MESSAGE_EN = {
  progressReason: "Converting Zotero fields...",
  noDocumentPreference:
    "Zotero document preferences were not found, so the document citation type could not be determined.",
  noFieldsFound: "No Zotero citation fields were found to convert.",
  invalidResponse: "The backend did not return any usable conversion results.",
  error: "An error occurred while converting Zotero fields: {message}",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { convert: CONVERT_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { convert: CONVERT_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { convert: CONVERT_MESSAGE_EN },
})

export async function onConvertEvent(): Promise<void> {
  try {
    const noteType = resolveZoteroNoteType()
    if (noteType === null) {
      alert(t("convert.noDocumentPreference"))
      return
    }

    const converted = await withProgress(t("convert.progressReason"), async () => {
      if (noteType === ZOTERO_NOTE_ENDNOTE) {
        // 尾注也转成 note-citation，不再退化为 in-text。
        return convertNoteCitations(NOTE_TYPE_ENDNOTE)
      }
      if (noteType === ZOTERO_NOTE_FOOTNOTE) {
        return convertNoteCitations(NOTE_TYPE_FOOTNOTE)
      }
      return convertIntextCitations()
    })

    if (converted) {
      notifyTaskpaneCitationsRefreshed()
    }
  }
  catch (error) {
    logError("Convert", "Failed to convert Zotero fields.", error)
    alert(t("convert.error", { message: getErrorMessage(error) }))
  }
}

function getErrorMessage(error: unknown): string {
  if (error instanceof Error) {
    return error.message
  }
  return String(error)
}

function resolveZoteroNoteType(): number | null {
  const data = readZoteroDocumentPreferenceData()
  if (!data) {
    return null
  }

  return parseZoteroDocumentPreferenceXml(data)
    ?? parseLegacyZoteroDocumentPreference(data)
}

function readZoteroDocumentPreferenceData(): string | null {
  const activeDocument = wps.ActiveDocument as unknown as {
    CustomDocumentProperties?: CustomDocumentProperties
    Variables?: DocumentVariables
  }

  const properties = activeDocument.CustomDocumentProperties
  const fragmentedPropertyValue = readCustomPropertyByFragments(properties, ZOTERO_PREF_PROPERTY)
  if (fragmentedPropertyValue !== null) {
    return fragmentedPropertyValue
  }

  const directPropertyValue = readCustomPropertyByName(properties, ZOTERO_PREF_PROPERTY)
  if (directPropertyValue !== null) {
    return directPropertyValue
  }

  const iteratedPropertyValue = readCustomPropertyByIteration(properties, ZOTERO_PREF_PROPERTY)
  if (iteratedPropertyValue !== null) {
    return iteratedPropertyValue
  }

  const fragmentedVariableValue = readVariableByFragments(activeDocument.Variables, ZOTERO_PREF_PROPERTY)
  if (fragmentedVariableValue !== null) {
    return fragmentedVariableValue
  }

  const variableValue = readVariableByName(activeDocument.Variables, ZOTERO_PREF_PROPERTY)
  if (variableValue !== null) {
    return variableValue
  }

  logWarn("Convert", "ZOTERO_PREF not found in custom properties or variables.")
  return null
}

function readCustomPropertyByFragments(
  properties: CustomDocumentProperties | undefined,
  name: string,
): string | null {
  if (!properties) {
    return null
  }

  const count = Number(properties.Count)
  if (!Number.isFinite(count) || count <= 0) {
    return null
  }

  const normalizedPrefix = `${name.toUpperCase()}_`
  const fragments = new Map<number, string>()
  for (let i = 1; i <= count; i += 1) {
    let property: CustomDocumentProperty
    try {
      property = properties.Item(i)
    }
    catch {
      continue
    }

    const propertyName = String(property?.Name ?? "").toUpperCase()
    if (!propertyName.startsWith(normalizedPrefix)) {
      continue
    }

    const suffix = propertyName.slice(normalizedPrefix.length)
    if (!/^\d+$/.test(suffix)) {
      continue
    }

    const partIndex = Number.parseInt(suffix, 10)
    if (partIndex <= 0 || fragments.has(partIndex)) {
      continue
    }

    fragments.set(
      partIndex,
      property.Value === undefined || property.Value === null
        ? ""
        : String(property.Value),
    )
  }

  return joinSequentialFragments(fragments)
}

function joinSequentialFragments(fragments: Map<number, string>): string | null {
  if (!fragments.has(1)) {
    return null
  }

  const combined: string[] = []
  for (let i = 1; ; i += 1) {
    const part = fragments.get(i)
    if (part === undefined) {
      break
    }
    combined.push(part)
  }

  return combined.join("")
}


function readCustomPropertyByName(
  properties: CustomDocumentProperties | undefined,
  name: string,
): string | null {
  if (!properties) {
    return null
  }

  try {
    const property = properties.Item(name)
    if (property?.Value === undefined || property?.Value === null) {
      return null
    }
    if (property.Name !== undefined && String(property.Name).toUpperCase() !== name) {
      return null
    }
    return String(property.Value)
  }
  catch {
    return null
  }
}

function readCustomPropertyByIteration(
  properties: CustomDocumentProperties | undefined,
  name: string,
): string | null {
  if (!properties) {
    return null
  }

  const count = Number(properties.Count)
  if (!Number.isFinite(count) || count <= 0) {
    return null
  }

  const expectedName = name.toUpperCase()
  for (let i = 1; i <= count; i += 1) {
    let property: CustomDocumentProperty
    try {
      property = properties.Item(i)
    }
    catch {
      continue
    }

    if (String(property?.Name ?? "").toUpperCase() !== expectedName) {
      continue
    }
    if (property.Value === undefined || property.Value === null) {
      return null
    }
    return String(property.Value)
  }

  return null
}

function readVariableByFragments(
  variables: DocumentVariables | undefined,
  name: string,
): string | null {
  if (!variables) {
    return null
  }

  const count = Number(variables.Count)
  if (!Number.isFinite(count) || count <= 0) {
    return null
  }

  const normalizedPrefix = `${name.toUpperCase()}_`
  const fragments = new Map<number, string>()
  for (let i = 1; i <= count; i += 1) {
    let variable: { Name?: unknown; Value?: unknown }
    try {
      variable = variables.Item(i)
    }
    catch {
      continue
    }

    const variableName = String(variable?.Name ?? "").toUpperCase()
    if (!variableName.startsWith(normalizedPrefix)) {
      continue
    }

    const suffix = variableName.slice(normalizedPrefix.length)
    if (!/^\d+$/.test(suffix)) {
      continue
    }

    const partIndex = Number.parseInt(suffix, 10)
    if (partIndex <= 0 || fragments.has(partIndex)) {
      continue
    }

    fragments.set(
      partIndex,
      variable.Value === undefined || variable.Value === null
        ? ""
        : String(variable.Value),
    )
  }

  return joinSequentialFragments(fragments)
}

function readVariableByName(
  variables: DocumentVariables | undefined,
  name: string,
): string | null {
  if (!variables) {
    return null
  }

  try {
    const variable = variables.Item(name)
    if (variable?.Value === undefined || variable?.Value === null) {
      return null
    }
    return String(variable.Value)
  }
  catch {
    // 宿主不支持按名访问时退回迭代。
  }

  const count = Number(variables.Count)
  if (!Number.isFinite(count) || count <= 0) {
    return null
  }

  const expectedName = name.toUpperCase()
  for (let i = 1; i <= count; i += 1) {
    let variable: { Name?: unknown; Value?: unknown }
    try {
      variable = variables.Item(i)
    }
    catch {
      continue
    }

    if (String(variable?.Name ?? "").toUpperCase() !== expectedName) {
      continue
    }
    if (variable.Value === undefined || variable.Value === null) {
      return null
    }
    return String(variable.Value)
  }

  return null
}

function parseZoteroDocumentPreferenceXml(data: string): number | null {
  const trimmed = data.trim()
  if (!trimmed.startsWith("<")) {
    return null
  }

  const doc = new DOMParser().parseFromString(trimmed, "application/xml")
  if (doc.getElementsByTagName("parsererror").length > 0) {
    return null
  }

  const prefs = doc.getElementsByTagName("pref")
  for (let i = 0; i < prefs.length; i += 1) {
    const pref = prefs.item(i)
    if (!pref || pref.getAttribute("name") !== "noteType") {
      continue
    }
    const value = pref.getAttribute("value")
    if (value === null || value.trim() === "") {
      return 0
    }
    const noteType = Number.parseInt(value, 10)
    return Number.isNaN(noteType) ? null : noteType
  }

  return 0
}

function parseLegacyZoteroDocumentPreference(data: string): number | null {
  const parts = data.split("::")
  if (parts.length < 5) {
    return null
  }

  if (parts[2] !== "note") {
    return 0
  }

  return parts[4] === "1" || parts[4] === "True"
    ? ZOTERO_NOTE_ENDNOTE
    : ZOTERO_NOTE_FOOTNOTE
}

async function convertIntextCitations(): Promise<boolean> {
  const targets = collectZoteroIntextFields()
  if (targets.length === 0) {
    alert(t("convert.noFieldsFound"))
    return false
  }

  const response = await requestConvert("intext-citation", targets)
  if (!response) {
    return false
  }

  let convertedCount = 0
  for (let i = targets.length - 1; i >= 0; i -= 1) {
    const target = targets[i]
    const converted = getConvertedIntextCitation(response, target.fieldId)
    if (!converted) {
      continue
    }

    const insertRange = createCollapsedRange(target.field.Result.Start)
    target.field.Delete()
    createIntextCitationAtRange(insertRange, converted)
    convertedCount += 1
  }

  if (convertedCount === 0) {
    alert(t("convert.invalidResponse"))
    return false
  }
  return true
}

/**
 * 把文档中的 Zotero 注释域原地转换为 Banyan note citation。
 *
 * 基准实现（VBA ReplaceZoteroFieldInNote）依赖活动锚点：先删旧域，再把锚点收缩到
 * 旧域起点插新域。WPS 里注释 story 的字符坐标是 story 内部坐标，插入范围必须从
 * `note.Range.Duplicate` 派生；活动锚点在 WPS 的可靠性也没有实测依据。因此这里改为
 * 先把新域插到旧域起点（`Code.Start - 1`，插入后该位置不变），渲染完成后再安全删除
 * 旧域：注释正文（用户文本、其他域）保持原样。失败时回滚新域，避免一个 note 里同时
 * 留下两个引注域。
 *
 * 样式种类取 note 实际所在的宿主集合（`noteTypeFromNote`），即使宿主层已经做过
 * 脚注↔尾注转换也能套对样式；`preferredNoteType` 只用于回写偏好。
 */
async function convertNoteCitations(preferredNoteType: NoteType): Promise<boolean> {
  const targets = collectZoteroNoteFields()
  if (targets.length === 0) {
    alert(t("convert.noFieldsFound"))
    return false
  }

  const response = await requestConvert("note-citation", targets)
  if (!response) {
    return false
  }

  let convertedCount = 0
  for (let i = targets.length - 1; i >= 0; i -= 1) {
    const target = targets[i]
    const converted = getConvertedNoteCitation(response, target.fieldId)
    if (!converted) {
      continue
    }
    if (replaceZoteroFieldInNote(target, converted)) {
      convertedCount += 1
    }
  }

  if (convertedCount === 0) {
    alert(t("convert.invalidResponse"))
    return false
  }

  // 转换成功后把注释种类写入已有偏好，后续新建引注沿用；没有偏好时不创建
  // （auto detection 会按文档中实际的注释判断）。
  await rememberNoteType(preferredNoteType)
  return true
}

/**
 * 在 note 内部原地替换 Zotero 域，保留注释正文与其它内容。
 *
 * 插入范围必须从 `note.Range.Duplicate` 派生：注释 story 的字符位置与主正文
 * 坐标互不相通。新域落位后最后才删除旧域，失败时回滚新域，避免一个 note 里
 * 同时留下两个引注域。
 */
function replaceZoteroFieldInNote(
  target: ZoteroNoteFieldTarget,
  converted: NoteCitation,
): boolean {
  let createdField: Wps.Field | null = null
  try {
    // 域起点 = 域代码起点前一个字符（域起始标记），与 getWholeFieldRange 同一算法。
    const insertPosition = target.field.Code.Start - 1
    const insertRange = duplicateRangeLike(target.note.Range, insertPosition, insertPosition)
    createdField = insertRange.Fields.Add(
      insertRange,
      wps.Enum.wdFieldAddin,
      citationFieldCode(converted.id),
      false,
    )
    createdField.Data = JSON.stringify(converted)
    renderStyledFieldWithData(
      createdField,
      (field) => applyNoteCitationStyleForType(field, target.noteType),
      converted,
      converted.content,
    )

    removeFieldSafely(target.field)
    return true
  }
  catch (error) {
    if (createdField) {
      removeFieldSafely(createdField)
    }
    logWarn("Convert", "Failed to replace a Zotero field in a note.", error)
    return false
  }
}

/**
 * 转换成功后把注释种类写进已有的 Banyan 偏好。
 *
 * 与 VBA 的 RememberNoteType 一致：没有 BANYAN_PREF 时直接跳过，不为转换创建偏好
 * （创建偏好需要后端样式，不属于转换流程）；此时依赖 auto detection。
 */
async function rememberNoteType(noteType: NoteType): Promise<void> {
  try {
    const pref = getLocalPreference()
    if (!pref) {
      return
    }
    pref.noteType = noteType
    await savePreference(pref)
  }
  catch (error) {
    logWarn("Convert", "Failed to remember the note type in preferences.", error)
  }
}

async function requestConvert(
  citationType: CitationType,
  targets: ZoteroFieldTarget[] | ZoteroNoteFieldTarget[],
): Promise<ConvertResponseData | null> {
  const fieldCodesById = new Map<string, string>()
  for (const target of targets) {
    const previous = fieldCodesById.get(target.fieldId)
    if (previous !== undefined && previous !== target.fieldCode) {
      logWarn(
        "Convert",
        `Found duplicated Zotero citation id with different field codes: ${target.fieldId}. Using the first occurrence.`
      )
      continue
    }
    fieldCodesById.set(target.fieldId, target.fieldCode)
  }

  const fields: ConvertFieldInput[] = [...fieldCodesById.entries()].map(([fieldId, fieldCode]) => ({
    fieldId,
    fieldCode,
  }))

  return request("convert", {
    documentId: getDocumentId(),
    citationType,
    fields,
  })
}

function collectZoteroIntextFields(): ZoteroFieldTarget[] {
  const targets: ZoteroFieldTarget[] = []
  const fields = wps.ActiveDocument.Fields

  for (let i = 1; i <= fields.Count; i += 1) {
    const field = fields.Item(i)
    const target = parseZoteroCitationField(field)
    if (target) {
      targets.push({
        field,
        fieldCode: target.fieldCode,
        fieldId: target.fieldId,
      })
    }
  }

  return targets
}

/**
 * 收集文档里所有 Zotero note 域（脚注 + 尾注）。
 *
 * 每个 note 只取第一个 Zotero citation 域、引用标记位置与 fieldId 的现有语义不变；
 * 两个集合里重复的 fieldId 仍由 `requestConvert` 去重。同时收集两类注释是因为
 * 用户可能先在宿主里做过“转换为尾注/脚注”，Zotero 域所在集合不一定与偏好一致。
 */
function collectZoteroNoteFields(): ZoteroNoteFieldTarget[] {
  const targets: ZoteroNoteFieldTarget[] = []
  collectZoteroNoteFieldsIn(wps.ActiveDocument.Footnotes, targets)
  // 旧版 WPS 可能没有 Endnotes API：失败只影响尾注域的转换。
  try {
    collectZoteroNoteFieldsIn(wps.ActiveDocument.Endnotes, targets)
  }
  catch (error) {
    logWarn("Convert", "Endnotes are not available in this host; skipped endnote fields.", error)
  }
  return targets
}

function collectZoteroNoteFieldsIn(
  notes: ZoteroNoteCollection,
  targets: ZoteroNoteFieldTarget[],
): void {
  for (let i = 1; i <= notes.Count; i += 1) {
    const note = notes.Item(i)
    for (let j = 1; j <= note.Range.Fields.Count; j += 1) {
      const field = note.Range.Fields.Item(j)
      const target = parseZoteroCitationField(field)
      if (!target) {
        continue
      }

      targets.push({
        note,
        field,
        fieldCode: target.fieldCode,
        fieldId: target.fieldId,
        noteType: noteTypeFromNote(note),
      })
      break
    }
  }
}

function parseZoteroCitationField(field: Wps.Field): {
  fieldCode: string
  fieldId: string
} | null {
  const fieldCode = readZoteroCitationCode(field)
  if (!fieldCode) {
    return null
  }

  const fieldId = readZoteroCitationId(fieldCode)
  if (!fieldId) {
    logWarn("Convert", "Skipped Zotero field without citationID.")
    return null
  }

  return {
    fieldCode,
    fieldId,
  }
}

function readZoteroCitationCode(field: Wps.Field): string | null {
  try {
    const codeText = String(field.Code.Text ?? "")
      .replace(/[\r\n]+/g, " ")
      .replace(/\s+/g, " ")
      .trim()

    if (!ZOTERO_CITATION_CODE_PREFIX_PATTERNS.some((pattern) => pattern.test(codeText))) {
      return null
    }

    const jsonStart = codeText.indexOf("{")
    const jsonEnd = codeText.lastIndexOf("}")
    if (jsonStart === -1 || jsonEnd < jsonStart) {
      return null
    }

    return codeText.slice(jsonStart, jsonEnd + 1)
  }
  catch (error) {
    logWarn("Convert", "Failed to read Zotero field code.", error)
    return null
  }
}

function readZoteroCitationId(fieldCode: string): string | null {
  try {
    const parsed = JSON.parse(fieldCode) as {
      citationID?: unknown
      CITATIONID?: unknown
    }

    if (typeof parsed.citationID === "string" && parsed.citationID) {
      return parsed.citationID
    }
    if (typeof parsed.CITATIONID === "string" && parsed.CITATIONID) {
      return parsed.CITATIONID
    }
    return null
  }
  catch (error) {
    logWarn("Convert", "Failed to parse Zotero citation code JSON.", error)
    return null
  }
}

function getConvertedIntextCitation(
  response: ConvertResponseData,
  fieldId: string,
): IntextCitation | null {
  const data = (response as Record<string, unknown>)[fieldId]
  if (!isIntextCitation(data)) {
    return null
  }
  return data
}

function getConvertedNoteCitation(
  response: ConvertResponseData,
  fieldId: string,
): NoteCitation | null {
  const data = (response as Record<string, unknown>)[fieldId]
  if (!isNoteCitation(data)) {
    return null
  }
  return data
}

function createCollapsedRange(position: number): Wps.Range {
  const range = wps.ActiveDocument.Range().Duplicate
  range.SetRange(position, position)
  return range
}
