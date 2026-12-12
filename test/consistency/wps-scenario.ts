import type { BibliographyLine, IntextCitation, NoteCitation } from "../../src/typings/style"
import type { NoteHandle, NoteType } from "../../src/utils/field"
import {
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  addBookmarkToField,
  applyNoteCitationStyleForType,
  applyStyleToField,
  bibliographyFieldCode,
  citationFieldCode,
  collectBibliographyFieldsInNoteStory,
  createIntextCitationAtRange,
  createNoteCitationAtRange,
  duplicateRangeLike,
  getBibliographyBookmarkName,
  getNoteStoryRange,
  getWholeFieldRange,
  noteTypeFromNote,
  parseBanyanFieldCode,
  rebuildNoteCitationAtRange,
  removeFieldSafely,
  removeNoteSafely,
  renderStyledFieldWithData,
} from "../../src/utils/field"
import { insertBibliography } from "../../src/modules/bibliography"
import scenarioData from "./scenario-data.json"

/**
 * WPS side of the cross-host consistency harness.
 *
 * Builds scenarios A-G against a throwaway document exactly like the Word side
 * (test/consistency/word-scenario.bas) and dumps the created fields as JSON in
 * the same schema. Both sides read their inputs from the shared
 * `scenario-data.json`, so only the two host implementations can cause a diff.
 *
 * Run it through the WPS debug bridge (dev server must be running):
 *
 * ```shell
 * npx wps-bridge run ./test/consistency/wps-scenario.ts \
 *   --arg "<本仓库>/test/consistency/out/wps-fields.json"
 * ```
 *
 * Without `--arg` the JSON is written to `%TEMP%\banyan-consistency-wps.json`;
 * the console line `[CONSISTENCY] wps-json=...` reports the path either way.
 */

type ScenarioData = {
  fixtureText: string
  styles: {
    bibliographyTitle: string
    bibliographyEntry: string
  }
  noteAnnotations: {
    footnote: string
    endnote: string
  }
  intextCitation: IntextCitation
  noteCitationFootnote: NoteCitation
  noteCitationEndnote: NoteCitation
  noteCitationFootnoteRebuilt: NoteCitation
  bibliographyLines: BibliographyLine[]
  endnoteCitationsForF: NoteCitation[]
  bibliographyLinesInEndnoteStory: BibliographyLine[]
  zoteroCitations: {
    footnote: string
    endnote: string
  }
  noteCitationConvertedFootnote: NoteCitation
  noteCitationConvertedEndnote: NoteCitation
}

type FieldRecord = {
  story: string
  storyIndex: number
  code: string
  codeRaw: string
  kind: string
  id: string
  data: unknown
  resultText: string
  styleName: string
  storyType: number
}

type NoteRecord = {
  kind: string
  storyIndex: number
  referenceText: string
  referenceStoryType: number
  bodyText: string
  fieldCount: number
}

type Totals = {
  mainTextFields: number
  footnoteCount: number
  endnoteCount: number
  footnoteFields: number
  endnoteFields: number
  bookmarks: number
}

type ScenarioRecord = {
  name: string
  title: string
  fields: FieldRecord[]
  notes: NoteRecord[]
  bookmarks: string[]
  totals: Totals
}

const data = scenarioData as unknown as ScenarioData

const STORY_MAIN_TEXT = "mainText"
const STORY_FOOTNOTE = "footnote"
const STORY_ENDNOTE = "endnote"
const STORY_ENDNOTE_STORY = "endnoteStory"

// --- Text / code normalization (must mirror word-scenario.bas) ------------

/** " ADDIN BANYAN_CITATION <id> " -> "BANYAN_CITATION <id>", whitespace squeezed. */
function normalizeFieldCode(codeText: string): string {
  let code = String(codeText ?? "").trim()
  if (/^ADDIN\s/i.test(code)) code = code.slice(6).trim()
  return code.replace(/\s+/g, " ")
}

/**
 * Strip story/field control characters and squeeze whitespace. Automatic note
 * numbering marks, paragraph marks and cell marks are host artifacts; the same
 * normalization is applied in word-scenario.bas and compare.mjs.
 */
function normalizeText(value: unknown): string {
  let text = String(value ?? "")
  text = text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "")
  text = text.replace(/[\r\n\t]/g, " ")
  return text.replace(/\s+/g, " ").trim()
}

// --- Capture helpers ------------------------------------------------------

function documentEndRange(): Wps.Range {
  const range = wps.ActiveDocument.Content.Duplicate
  range.Collapse(wps.Enum.wdCollapseEnd)
  return range
}

function readFieldData(field: Wps.Field): unknown {
  const dataText = String(field.Data ?? "")
  if (dataText.length === 0) return null
  try {
    return JSON.parse(dataText) as unknown
  }
  catch {
    return null
  }
}

function styleNameOf(field: Wps.Field): string {
  try {
    const style = field.Result.Style as unknown
    if (typeof style === "string") return style
    if (style && typeof style === "object" && "NameLocal" in style) {
      return String((style as { NameLocal?: unknown }).NameLocal ?? "")
    }
  }
  catch {
    // Style name is informational only; never fail the harness on it.
  }
  return ""
}

function fieldRecord(field: Wps.Field, story: string, storyIndex: number): FieldRecord {
  const codeRaw = String(field.Code.Text ?? "")
  const parsed = parseBanyanFieldCode(codeRaw)
  return {
    story,
    storyIndex,
    code: normalizeFieldCode(codeRaw),
    codeRaw,
    kind: parsed?.kind ?? "unknown",
    id: parsed?.id ?? "",
    data: readFieldData(field),
    resultText: normalizeText(field.Result.Text),
    styleName: styleNameOf(field),
    storyType: field.Result.StoryType,
  }
}

function noteRecord(note: NoteHandle, kind: NoteType, storyIndex: number): NoteRecord {
  return {
    kind,
    storyIndex,
    referenceText: normalizeText(note.Reference.Text),
    referenceStoryType: note.Reference.StoryType,
    bodyText: normalizeText(note.Range.Text),
    fieldCount: note.Range.Fields.Count,
  }
}

function countBanyanFields(fields: Wps.Fields): number {
  let total = 0
  for (let index = 1; index <= fields.Count; index += 1) {
    if (parseBanyanFieldCode(fields.Item(index).Code.Text) !== null) total += 1
  }
  return total
}

function countNoteFields(notes: Wps.Footnotes | Wps.Endnotes): number {
  let total = 0
  for (let index = 1; index <= notes.Count; index += 1) {
    total += countBanyanFields(notes.Item(index).Range.Fields)
  }
  return total
}

function visibleBookmarkNames(): string[] {
  const names: string[] = []
  const bookmarks = wps.ActiveDocument.Bookmarks
  for (let index = 1; index <= bookmarks.Count; index += 1) {
    const name = String(bookmarks.Item(index).Name ?? "")
    if (!name.startsWith("_")) names.push(name)
  }
  return names
}

function bookmarkSnapshot(): Set<string> {
  return new Set(visibleBookmarkNames())
}

function addedBookmarks(before: Set<string>): string[] {
  return visibleBookmarkNames().filter(name => !before.has(name))
}

function removeAddedBookmarks(before: Set<string>): void {
  const bookmarks = wps.ActiveDocument.Bookmarks
  for (let index = bookmarks.Count; index >= 1; index -= 1) {
    const name = String(bookmarks.Item(index).Name ?? "")
    if (!name.startsWith("_") && !before.has(name)) {
      try {
        bookmarks.Item(index).Delete()
      }
      catch (error) {
        console.warn(`[CONSISTENCY] Failed to delete bookmark "${name}".`, error)
      }
    }
  }
}

function totals(): Totals {
  const document = wps.ActiveDocument
  return {
    mainTextFields: countBanyanFields(document.Content.Fields),
    footnoteCount: document.Footnotes.Count,
    endnoteCount: document.Endnotes.Count,
    footnoteFields: countNoteFields(document.Footnotes),
    endnoteFields: countNoteFields(document.Endnotes),
    bookmarks: visibleBookmarkNames().length,
  }
}

function newScenario(name: string, title: string): ScenarioRecord {
  return {
    name,
    title,
    fields: [],
    notes: [],
    bookmarks: [],
    totals: {
      mainTextFields: 0,
      footnoteCount: 0,
      endnoteCount: 0,
      footnoteFields: 0,
      endnoteFields: 0,
      bookmarks: 0,
    },
  }
}

/**
 * Insert the user annotation immediately after the whole citation field (inside
 * the note body) so the annotation survives a note rebuild in scenario D.
 */
function appendNoteAnnotation(field: Wps.Field, annotationText: string): void {
  if (!annotationText) return
  const wholeRange = getWholeFieldRange(field)
  wholeRange.Collapse(wps.Enum.wdCollapseEnd)
  wholeRange.InsertAfter(annotationText)
}

// --- Scenarios A-E (mirror word-scenario.bas) -----------------------------

function scenarioA(): ScenarioRecord {
  const scenario = newScenario("A-intext-citation", "in-text citation create")
  const bookmarksBefore = bookmarkSnapshot()

  const field = createIntextCitationAtRange(documentEndRange(), data.intextCitation)
  scenario.fields.push(fieldRecord(field, STORY_MAIN_TEXT, 0))
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  removeFieldSafely(field)
  return scenario
}

function scenarioB(): ScenarioRecord {
  const scenario = newScenario("B-footnote-note-citation", "footnote note citation create")
  const bookmarksBefore = bookmarkSnapshot()

  const created = createNoteCitationAtRange(
    documentEndRange(),
    data.noteCitationFootnote,
    NOTE_TYPE_FOOTNOTE,
  )
  appendNoteAnnotation(created.field, data.noteAnnotations.footnote)
  scenario.fields.push(fieldRecord(created.field, STORY_FOOTNOTE, 1))
  scenario.notes.push(noteRecord(created.note, NOTE_TYPE_FOOTNOTE, 1))
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  removeNoteSafely(created.note)
  return scenario
}

function scenarioC(): ScenarioRecord {
  const scenario = newScenario("C-endnote-note-citation", "endnote note citation create")
  const bookmarksBefore = bookmarkSnapshot()

  const created = createNoteCitationAtRange(
    documentEndRange(),
    data.noteCitationEndnote,
    NOTE_TYPE_ENDNOTE,
  )
  appendNoteAnnotation(created.field, data.noteAnnotations.endnote)
  scenario.fields.push(fieldRecord(created.field, STORY_ENDNOTE, 1))
  scenario.notes.push(noteRecord(created.note, NOTE_TYPE_ENDNOTE, 1))
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  removeNoteSafely(created.note)
  return scenario
}

function scenarioD(): ScenarioRecord {
  const scenario = newScenario("D-note-citation-rebuild", "note citation rebuild after reference change (1 -> [42])")
  const bookmarksBefore = bookmarkSnapshot()

  const created = createNoteCitationAtRange(
    documentEndRange(),
    data.noteCitationFootnote,
    NOTE_TYPE_FOOTNOTE,
  )
  appendNoteAnnotation(created.field, data.noteAnnotations.footnote)

  const rebuilt = rebuildNoteCitationAtRange(
    created.note,
    created.field,
    data.noteCitationFootnoteRebuilt,
    NOTE_TYPE_FOOTNOTE,
  )
  if (!rebuilt) throw new Error("Scenario D: rebuildNoteCitationAtRange returned null.")

  scenario.fields.push(fieldRecord(rebuilt.field, STORY_FOOTNOTE, 1))
  scenario.notes.push(noteRecord(rebuilt.note, NOTE_TYPE_FOOTNOTE, 1))
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  removeNoteSafely(rebuilt.note)
  return scenario
}

function scenarioE(): ScenarioRecord {
  const scenario = newScenario("E-bibliography-block", "main-text bibliography block: 1 title + 2 entries")
  const bookmarksBefore = bookmarkSnapshot()

  const createdFields: Wps.Field[] = []
  const cursor = documentEndRange()
  const lines = data.bibliographyLines

  for (let index = 0; index < lines.length; index += 1) {
    const line = lines[index]
    const field = cursor.Fields.Add(
      cursor,
      wps.Enum.wdFieldAddin,
      bibliographyFieldCode(line.id),
      false,
    )
    field.Data = JSON.stringify(line)
    const styleName = line.type === "bibliography-title"
      ? data.styles.bibliographyTitle
      : data.styles.bibliographyEntry
    renderStyledFieldWithData(
      field,
      target => applyStyleToField(target, styleName, "paragraph"),
      line,
      line.content,
    )
    if (line.type === "bibliography-entry") {
      addBookmarkToField(field, getBibliographyBookmarkName(line.id))
    }
    scenario.fields.push(fieldRecord(field, STORY_MAIN_TEXT, 0))
    createdFields.push(field)

    if (index < lines.length - 1) {
      const after = getWholeFieldRange(field)
      after.Collapse(wps.Enum.wdCollapseEnd)
      after.InsertAfter("\r")
      after.Collapse(wps.Enum.wdCollapseEnd)
      cursor.SetRange(after.Start, after.End)
    }
  }

  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  for (let index = createdFields.length - 1; index >= 0; index -= 1) {
    removeFieldSafely(createdFields[index])
  }
  removeAddedBookmarks(bookmarksBefore)
  return scenario
}

// --- Scenario F: endnote-story bibliography block -------------------------

function scenarioF(): ScenarioRecord {
  const scenario = newScenario(
    "F-endnote-story-bibliography",
    "endnote-story global bibliography block: 1 title + 2 entries after 2 endnote citations",
  )
  const bookmarksBefore = bookmarkSnapshot()

  // 1) Two endnote note citations so the document has an endnote pool.
  const notes: NoteHandle[] = []
  const citationFields: Wps.Field[] = []
  for (const citationData of data.endnoteCitationsForF) {
    const created = createNoteCitationAtRange(documentEndRange(), citationData, NOTE_TYPE_ENDNOTE)
    notes.push(created.note)
    citationFields.push(created.field)
  }

  // 2) Start a fresh paragraph at the end of the endnote story (what
  //    modBibliography.AddEndnoteGlobalBibliography does before inserting) and
  //    put the block there through the production story-safe helper.
  const story = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
  if (!story) throw new Error("Scenario F: no endnote story.")
  const storyEnd = story.End - 1
  const paragraphRange = duplicateRangeLike(story, storyEnd, storyEnd)
  paragraphRange.InsertParagraphAfter()

  const refreshedStory = getNoteStoryRange(NOTE_TYPE_ENDNOTE)
  if (!refreshedStory) throw new Error("Scenario F: the endnote story disappeared.")
  const insertRange = refreshedStory.Duplicate
  insertRange.Collapse(wps.Enum.wdCollapseEnd)
  insertBibliography(insertRange, data.bibliographyLinesInEndnoteStory, {
    bibliographyTitleStyle: data.styles.bibliographyTitle,
    bibliographyEntryStyle: data.styles.bibliographyEntry,
  })

  for (let index = 0; index < citationFields.length; index += 1) {
    scenario.fields.push(fieldRecord(citationFields[index], STORY_ENDNOTE, index + 1))
  }
  const blockFields = collectBibliographyFieldsInNoteStory(NOTE_TYPE_ENDNOTE)
  for (const field of blockFields) {
    scenario.fields.push(fieldRecord(field, STORY_ENDNOTE_STORY, 0))
  }
  for (let index = 0; index < notes.length; index += 1) {
    scenario.notes.push(noteRecord(notes[index], NOTE_TYPE_ENDNOTE, index + 1))
  }
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  // Cleanup: block fields, bookmarks, then the endnotes (reverse order).
  for (let index = blockFields.length - 1; index >= 0; index -= 1) {
    removeFieldSafely(blockFields[index])
  }
  removeAddedBookmarks(bookmarksBefore)
  for (let index = notes.length - 1; index >= 0; index -= 1) {
    removeNoteSafely(notes[index])
  }
  return scenario
}

// --- Scenario G: Zotero note field -> Banyan note citation ----------------

function scenarioG(): ScenarioRecord {
  const scenario = newScenario(
    "G-zotero-note-conversion",
    "Zotero note field converted in place to a Banyan note citation (annotation kept)",
  )
  const bookmarksBefore = bookmarkSnapshot()

  const footnoteNote = createZoteroNote(
    NOTE_TYPE_FOOTNOTE,
    "1",
    data.zoteroCitations.footnote,
    data.noteAnnotations.footnote,
  )
  const footnoteField = convertZoteroNoteField(
    footnoteNote.note,
    footnoteNote.field,
    data.noteCitationConvertedFootnote,
  )

  const endnoteNote = createZoteroNote(
    NOTE_TYPE_ENDNOTE,
    "1",
    data.zoteroCitations.endnote,
    data.noteAnnotations.endnote,
  )
  const endnoteField = convertZoteroNoteField(
    endnoteNote.note,
    endnoteNote.field,
    data.noteCitationConvertedEndnote,
  )

  scenario.fields.push(fieldRecord(footnoteField, STORY_FOOTNOTE, 1))
  scenario.fields.push(fieldRecord(endnoteField, STORY_ENDNOTE, 1))
  scenario.notes.push(noteRecord(footnoteNote.note, NOTE_TYPE_FOOTNOTE, 1))
  scenario.notes.push(noteRecord(endnoteNote.note, NOTE_TYPE_ENDNOTE, 1))
  scenario.bookmarks = addedBookmarks(bookmarksBefore)
  scenario.totals = totals()

  removeNoteSafely(endnoteNote.note)
  removeNoteSafely(footnoteNote.note)
  return scenario
}

// --- Zotero fixture helpers -----------------------------------------------

/** Create a note whose body is a Zotero ADDIN field followed by the user annotation. */
function createZoteroNote(
  noteType: NoteType,
  referenceText: string,
  zoteroCode: string,
  annotationText: string,
): { note: NoteHandle, field: Wps.Field } {
  const note = noteType === NOTE_TYPE_ENDNOTE
    ? wps.ActiveDocument.Endnotes.Add(documentEndRange(), referenceText)
    : wps.ActiveDocument.Footnotes.Add(documentEndRange(), referenceText)
  const noteStart = note.Range.Duplicate
  noteStart.Collapse(wps.Enum.wdCollapseStart)
  const zoteroField = noteStart.Fields.Add(
    noteStart,
    wps.Enum.wdFieldAddin,
    zoteroCode,
    false,
  )
  appendNoteAnnotation(zoteroField, annotationText)
  return { note, field: zoteroField }
}

/**
 * Mirror of convert.ts `replaceZoteroFieldInNote` (that function is module
 * private and driven by the backend response): insert the Banyan field at the
 * old field start, render it, then remove the old Zotero field. The note itself
 * and the user annotation are never touched.
 */
function convertZoteroNoteField(
  note: NoteHandle,
  zoteroField: Wps.Field,
  converted: NoteCitation,
): Wps.Field {
  const insertPosition = zoteroField.Code.Start - 1
  const insertRange = duplicateRangeLike(note.Range, insertPosition, insertPosition)
  const field = insertRange.Fields.Add(
    insertRange,
    wps.Enum.wdFieldAddin,
    citationFieldCode(converted.id),
    false,
  )
  field.Data = JSON.stringify(converted)
  renderStyledFieldWithData(
    field,
    target => applyNoteCitationStyleForType(target, noteTypeFromNote(note)),
    converted,
    converted.content,
  )
  removeFieldSafely(zoteroField)
  return field
}

// --- Output file plumbing -------------------------------------------------

function resolveOutputPath(argument: unknown): string {
  if (typeof argument === "string" && argument.trim().length > 0) {
    return argument.trim()
  }
  const tempPath = wps.Env.GetTempPath()
  const separator = tempPath.endsWith("\\") || tempPath.endsWith("/") ? "" : "\\"
  return `${tempPath}${separator}banyan-consistency-wps.json`
}

function ensureParentDirectory(filePath: string): void {
  const normalized = filePath.replace(/\//g, "\\")
  const lastSeparator = normalized.lastIndexOf("\\")
  if (lastSeparator <= 0) return
  const directory = normalized.slice(0, lastSeparator)
  try {
    if (wps.FileSystem.Exists(directory)) return
    wps.FileSystem.Mkdir(directory)
  }
  catch (error) {
    console.warn(`[CONSISTENCY] Could not create output directory "${directory}".`, error)
  }
}

function writeTextFile(filePath: string, text: string): boolean {
  try {
    if (wps.FileSystem.WriteFile(filePath, text)) return true
  }
  catch (error) {
    console.warn("[CONSISTENCY] FileSystem.WriteFile failed, trying writeFileString.", error)
  }
  try {
    return Boolean(wps.FileSystem.writeFileString(filePath, text))
  }
  catch (error) {
    console.error("[CONSISTENCY] FileSystem.writeFileString failed.", error)
    return false
  }
}

function timestamp(): string {
  const now = new Date()
  const pad = (value: number) => String(value).padStart(2, "0")
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}T${pad(now.getHours())}:${pad(now.getMinutes())}:${pad(now.getSeconds())}`
}

// --- Entry point ----------------------------------------------------------

export default async function runWpsConsistencyScenario(
  outputPathArgument?: unknown,
): Promise<Record<string, unknown>> {
  const originalDocument = Application.ActiveDocument
  const originalRange = originalDocument ? wps.Selection.Range.Duplicate : null
  const originalScreenUpdating = Application.ScreenUpdating
  let scenarioDocument: Wps.Document | null = null

  try {
    Application.ScreenUpdating = false
    scenarioDocument = Application.Documents.Add()
    scenarioDocument.Activate()
    scenarioDocument.Content.Text = data.fixtureText

    const scenarios = [
      scenarioA(),
      scenarioB(),
      scenarioC(),
      scenarioD(),
      scenarioE(),
      scenarioF(),
      scenarioG(),
    ]
    const fieldRecordCount = scenarios.reduce((sum, scenario) => sum + scenario.fields.length, 0)
    const output = {
      schemaVersion: 2,
      host: "wps",
      hostVersion: `WPS ${Application.Version}`,
      generatedAt: timestamp(),
      fixtureText: data.fixtureText,
      scenarios,
    }

    const outputPath = resolveOutputPath(outputPathArgument)
    ensureParentDirectory(outputPath)
    const jsonText = `${JSON.stringify(output, null, "\t")}\n`
    if (!writeTextFile(outputPath, jsonText)) {
      throw new Error(`Could not write consistency JSON to ${outputPath}`)
    }

    console.info(`[CONSISTENCY] wps-json=${outputPath} scenarios=${scenarios.length} fieldRecords=${fieldRecordCount}`)
    return {
      path: outputPath,
      scenarios: scenarios.length,
      fieldRecords: fieldRecordCount,
    }
  }
  finally {
    Application.ScreenUpdating = originalScreenUpdating
    try {
      scenarioDocument?.Close(wps.Enum.wdDoNotSaveChanges)
    }
    catch (error) {
      console.warn("[CONSISTENCY] Failed to close the temporary document.", error)
    }
    try {
      originalDocument?.Activate()
      originalRange?.Select()
    }
    catch (error) {
      console.warn("[CONSISTENCY] Failed to restore the original document.", error)
    }
  }
}
