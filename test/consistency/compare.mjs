#!/usr/bin/env node
/**
 * Cross-host field consistency comparison (Word/VBA vs WPS).
 *
 * Reads the two JSON dumps produced by:
 *   - test/consistency/run-word.ps1        -> out/word-fields.json
 *   - test/consistency/wps-scenario.ts     -> out/wps-fields.json (or %TEMP%)
 * and compares the fields both hosts created for the same scenarios (A-G).
 *
 * Compared per field: story, story index, host story type, normalized field
 * code, Field.Data (deep JSON equality), rendered result text.
 * Compared per note: note kind, index, reference text, reference story type,
 * body text, field count.
 * Compared per scenario: created bookmark names and Banyan field totals.
 *
 * Deliberate tolerances (host artifacts, not product output):
 *   - field code: "ADDIN" prefix and any whitespace differences are ignored;
 *   - texts: control characters (automatic numbering marks, note reference
 *     marks, cell marks), CR/LF/TAB and repeated whitespace are normalized;
 *   - bookmarks whose name starts with "_" are host-internal (hidden) and are
 *     ignored;
 *   - styleName / codeRaw are diagnostic only and never compared.
 *
 * Usage:
 *   node test/consistency/compare.mjs [--word <path>] [--wps <path>] [--verbose]
 *
 * Exit code: 0 = all scenarios match, 1 = difference(s) found,
 *            2 = usage/file error.
 */

import fs from "node:fs"
import path from "node:path"
import { fileURLToPath } from "node:url"

const SCRIPT_DIR = path.dirname(fileURLToPath(import.meta.url))
const DEFAULT_WORD_PATH = path.join(SCRIPT_DIR, "out", "word-fields.json")
const DEFAULT_WPS_PATH = path.join(SCRIPT_DIR, "out", "wps-fields.json")
const MAX_DIFFS_PER_FIELD = 6
const MAX_VALUE_LENGTH = 320

function printUsage() {
  console.log(`Usage: node test/consistency/compare.mjs [options]

Options:
  --word <path>   Word side JSON (default: ${DEFAULT_WORD_PATH})
  --wps <path>    WPS side JSON  (default: ${DEFAULT_WPS_PATH})
  --verbose       print a PASS line per compared aspect, not just per scenario
  --help          show this help
`)
}

function parseCli(argv) {
  const options = {
    wordPath: DEFAULT_WORD_PATH,
    wpsPath: DEFAULT_WPS_PATH,
    verbose: false,
  }
  const positionals = []
  for (let index = 0; index < argv.length; index += 1) {
    const argument = argv[index]
    if (argument === "--help" || argument === "-h") {
      options.help = true
    }
    else if (argument === "--verbose") {
      options.verbose = true
    }
    else if (argument === "--word" || argument === "--wps") {
      const value = argv[index + 1]
      if (!value) {
        throw new Error(`${argument} requires a file path`)
      }
      if (argument === "--word") options.wordPath = value
      else options.wpsPath = value
      index += 1
    }
    else if (argument.startsWith("-")) {
      throw new Error(`Unknown option: ${argument}`)
    }
    else {
      positionals.push(argument)
    }
  }
  if (positionals.length > 0) options.wordPath = positionals[0]
  if (positionals.length > 1) options.wpsPath = positionals[1]
  if (positionals.length > 2) throw new Error("Too many positional arguments")
  return options
}

// --- Text normalization (mirror word-scenario.bas / wps-scenario.ts) ------

function normalizeText(value) {
  let text = String(value ?? "")
  text = text.replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, "")
  text = text.replace(/[\r\n\t]/g, " ")
  return text.replace(/\s+/g, " ").trim()
}

function normalizeFieldCode(value) {
  let code = String(value ?? "").trim()
  if (/^ADDIN\s/i.test(code)) code = code.slice(6).trim()
  return code.replace(/\s+/g, " ")
}

/** Sorted, de-duplicated visible bookmark names. */
function normalizeBookmarks(value) {
  if (!Array.isArray(value)) return []
  const names = value
    .map(name => String(name ?? ""))
    .filter(name => name.length > 0 && !name.startsWith("_"))
  return [...new Set(names)].sort()
}

// --- Structural comparison ------------------------------------------------

function shorten(value) {
  let text
  try {
    text = JSON.stringify(value)
  }
  catch {
    text = String(value)
  }
  if (text === undefined) text = "undefined"
  return text.length > MAX_VALUE_LENGTH ? `${text.slice(0, MAX_VALUE_LENGTH)}...` : text
}

function isPlainObject(value) {
  return value !== null && typeof value === "object" && !Array.isArray(value)
}

/**
 * Collect structural differences between two JSON values. Object key order is
 * irrelevant; array order, value types and primitive values must match.
 */
function collectDiffs(expected, actual, location, diffs) {
  if (diffs.length >= MAX_DIFFS_PER_FIELD) return
  if (Object.is(expected, actual)) return

  if (Array.isArray(expected) || Array.isArray(actual)) {
    if (!Array.isArray(expected) || !Array.isArray(actual)) {
      diffs.push(`${location}: type mismatch (word=${shorten(expected)}, wps=${shorten(actual)})`)
      return
    }
    if (expected.length !== actual.length) {
      diffs.push(`${location}: array length ${expected.length} vs ${actual.length}`)
    }
    const sharedLength = Math.min(expected.length, actual.length)
    for (let index = 0; index < sharedLength; index += 1) {
      collectDiffs(expected[index], actual[index], `${location}[${index}]`, diffs)
      if (diffs.length >= MAX_DIFFS_PER_FIELD) return
    }
    return
  }

  if (isPlainObject(expected) || isPlainObject(actual)) {
    if (!isPlainObject(expected) || !isPlainObject(actual)) {
      diffs.push(`${location}: type mismatch (word=${shorten(expected)}, wps=${shorten(actual)})`)
      return
    }
    const keys = new Set([...Object.keys(expected), ...Object.keys(actual)])
    for (const key of [...keys].sort()) {
      const keyLocation = location ? `${location}.${key}` : key
      if (!(key in expected)) {
        diffs.push(`${keyLocation}: missing on word side (wps=${shorten(actual[key])})`)
      }
      else if (!(key in actual)) {
        diffs.push(`${keyLocation}: missing on wps side (word=${shorten(expected[key])})`)
      }
      else {
        collectDiffs(expected[key], actual[key], keyLocation, diffs)
      }
      if (diffs.length >= MAX_DIFFS_PER_FIELD) return
    }
    return
  }

  if (typeof expected === "number" && typeof actual === "number" && Number.isNaN(expected) && Number.isNaN(actual)) {
    return
  }
  if (typeof expected !== typeof actual) {
    diffs.push(`${location}: type mismatch (word=${typeof expected} ${shorten(expected)}, wps=${typeof actual} ${shorten(actual)})`)
    return
  }
  diffs.push(`${location}: word=${shorten(expected)} wps=${shorten(actual)}`)
}

function compareJson(label, expected, actual, failures) {
  const diffs = []
  collectDiffs(expected, actual, label, diffs)
  for (const diff of diffs) failures.push(diff)
  return diffs.length === 0
}

// --- Scenario comparison --------------------------------------------------

function sumFieldCount(scenarios) {
  let total = 0
  for (const scenario of scenarios) total += Array.isArray(scenario.fields) ? scenario.fields.length : 0
  return total
}

function compareFields(wordScenario, wpsScenario, failures) {
  const wordFields = Array.isArray(wordScenario.fields) ? wordScenario.fields : []
  const wpsFields = Array.isArray(wpsScenario.fields) ? wpsScenario.fields : []
  if (wordFields.length !== wpsFields.length) {
    failures.push(`fields: count mismatch (word=${wordFields.length}, wps=${wpsFields.length})`)
  }

  const sharedLength = Math.min(wordFields.length, wpsFields.length)
  for (let index = 0; index < sharedLength; index += 1) {
    const wordField = wordFields[index]
    const wpsField = wpsFields[index]
    const location = `fields[${index}]`

    if (String(wordField.story) !== String(wpsField.story)) {
      failures.push(`${location}.story: word=${shorten(wordField.story)} wps=${shorten(wpsField.story)}`)
    }
    if (Number(wordField.storyIndex) !== Number(wpsField.storyIndex)) {
      failures.push(`${location}.storyIndex: word=${shorten(wordField.storyIndex)} wps=${shorten(wpsField.storyIndex)}`)
    }
    // Host story enum: 1 = main text, 2 = footnotes, 3 = endnotes. Scenario F
    // uses it to prove the bibliography block really landed in the endnote story.
    if (Number(wordField.storyType) !== Number(wpsField.storyType)) {
      failures.push(`${location}.storyType: word=${shorten(wordField.storyType)} wps=${shorten(wpsField.storyType)}`)
    }
    const wordCode = normalizeFieldCode(wordField.code)
    const wpsCode = normalizeFieldCode(wpsField.code)
    if (wordCode !== wpsCode) {
      failures.push(`${location}.code: word=${shorten(wordCode)} wps=${shorten(wpsCode)}`)
    }
    compareJson(`${location}.data`, wordField.data ?? null, wpsField.data ?? null, failures)
    const wordResultText = normalizeText(wordField.resultText)
    const wpsResultText = normalizeText(wpsField.resultText)
    if (wordResultText !== wpsResultText) {
      failures.push(`${location}.resultText: word=${shorten(wordResultText)} wps=${shorten(wpsResultText)}`)
    }
  }
}

function compareNotes(wordScenario, wpsScenario, failures) {
  const wordNotes = Array.isArray(wordScenario.notes) ? wordScenario.notes : []
  const wpsNotes = Array.isArray(wpsScenario.notes) ? wpsScenario.notes : []
  if (wordNotes.length !== wpsNotes.length) {
    failures.push(`notes: count mismatch (word=${wordNotes.length}, wps=${wpsNotes.length})`)
  }

  const sharedLength = Math.min(wordNotes.length, wpsNotes.length)
  for (let index = 0; index < sharedLength; index += 1) {
    const wordNote = wordNotes[index]
    const wpsNote = wpsNotes[index]
    const location = `notes[${index}]`

    if (String(wordNote.kind) !== String(wpsNote.kind)) {
      failures.push(`${location}.kind: word=${shorten(wordNote.kind)} wps=${shorten(wpsNote.kind)}`)
    }
    if (Number(wordNote.storyIndex) !== Number(wpsNote.storyIndex)) {
      failures.push(`${location}.storyIndex: word=${shorten(wordNote.storyIndex)} wps=${shorten(wpsNote.storyIndex)}`)
    }
    // The reference mark must stay in the main text story (1) on both hosts.
    if (Number(wordNote.referenceStoryType) !== Number(wpsNote.referenceStoryType)) {
      failures.push(`${location}.referenceStoryType: word=${shorten(wordNote.referenceStoryType)} wps=${shorten(wpsNote.referenceStoryType)}`)
    }
    if (Number(wordNote.fieldCount) !== Number(wpsNote.fieldCount)) {
      failures.push(`${location}.fieldCount: word=${shorten(wordNote.fieldCount)} wps=${shorten(wpsNote.fieldCount)}`)
    }
    const wordReference = normalizeText(wordNote.referenceText)
    const wpsReference = normalizeText(wpsNote.referenceText)
    if (wordReference !== wpsReference) {
      failures.push(`${location}.referenceText: word=${shorten(wordReference)} wps=${shorten(wpsReference)}`)
    }
    const wordBody = normalizeText(wordNote.bodyText)
    const wpsBody = normalizeText(wpsNote.bodyText)
    if (wordBody !== wpsBody) {
      failures.push(`${location}.bodyText: word=${shorten(wordBody)} wps=${shorten(wpsBody)}`)
    }
  }
}

function compareScenario(wordScenario, wpsScenario, verbose) {
  const failures = []

  compareFields(wordScenario, wpsScenario, failures)
  compareNotes(wordScenario, wpsScenario, failures)

  const wordBookmarks = normalizeBookmarks(wordScenario.bookmarks)
  const wpsBookmarks = normalizeBookmarks(wpsScenario.bookmarks)
  compareJson("bookmarks", wordBookmarks, wpsBookmarks, failures)
  compareJson("totals", wordScenario.totals ?? null, wpsScenario.totals ?? null, failures)

  const passed = failures.length === 0
  const label = String(wordScenario.name ?? wpsScenario.name ?? "<unnamed>")
  if (passed) {
    console.log(`[PASS] ${label}`)
    if (verbose) {
      console.log(`       fields=${(wordScenario.fields ?? []).length} notes=${(wordScenario.notes ?? []).length} bookmarks=${wordBookmarks.length}`)
    }
  }
  else {
    console.log(`[FAIL] ${label}`)
    for (const failure of failures) console.log(`       ${failure}`)
  }
  return { label, passed, failures }
}

// --- Load / main ----------------------------------------------------------

function loadJson(filePath) {
  let rawText
  try {
    rawText = fs.readFileSync(filePath, "utf8")
  }
  catch (error) {
    throw new Error(`Cannot read ${filePath}: ${error.message}`)
  }
  const text = rawText.replace(/^\uFEFF/, "")
  if (text.trim().length === 0) throw new Error(`File is empty: ${filePath}`)
  try {
    return JSON.parse(text)
  }
  catch (error) {
    throw new Error(`Invalid JSON in ${filePath}: ${error.message}`)
  }
}

function validateDump(dump, filePath) {
  if (!dump || typeof dump !== "object") throw new Error(`Unexpected JSON root in ${filePath}`)
  if (!Array.isArray(dump.scenarios)) throw new Error(`Missing "scenarios" array in ${filePath}`)
  for (const scenario of dump.scenarios) {
    if (!scenario || typeof scenario.name !== "string") {
      throw new Error(`Scenario without a name in ${filePath}`)
    }
  }
}

function main() {
  let options
  try {
    options = parseCli(process.argv.slice(2))
  }
  catch (error) {
    console.error(`[ERROR] ${error.message}`)
    printUsage()
    return 2
  }
  if (options.help) {
    printUsage()
    return 0
  }

  let wordDump
  let wpsDump
  try {
    wordDump = loadJson(options.wordPath)
    wpsDump = loadJson(options.wpsPath)
    validateDump(wordDump, options.wordPath)
    validateDump(wpsDump, options.wpsPath)
  }
  catch (error) {
    console.error(`[ERROR] ${error.message}`)
    return 2
  }

  console.log(`[INFO] word: ${options.wordPath} (host=${wordDump.host ?? "?"}, version=${wordDump.hostVersion ?? "?"}, generatedAt=${wordDump.generatedAt ?? "?"})`)
  console.log(`[INFO] wps:  ${options.wpsPath} (host=${wpsDump.host ?? "?"}, version=${wpsDump.hostVersion ?? "?"}, generatedAt=${wpsDump.generatedAt ?? "?"})`)
  if (String(wordDump.host ?? "") === String(wpsDump.host ?? "")) {
    console.log(`[WARN] both files report host="${wordDump.host}" - are the two sides swapped?`)
  }
  if (normalizeText(wordDump.fixtureText) !== normalizeText(wpsDump.fixtureText)) {
    console.log(`[WARN] fixtureText differs: word=${shorten(wordDump.fixtureText)} wps=${shorten(wpsDump.fixtureText)}`)
  }

  const wordScenarios = new Map(wordDump.scenarios.map(scenario => [scenario.name, scenario]))
  const wpsScenarios = new Map(wpsDump.scenarios.map(scenario => [scenario.name, scenario]))
  const orderedNames = [...wordScenarios.keys()]
  for (const name of wpsScenarios.keys()) {
    if (!wordScenarios.has(name)) orderedNames.push(name)
  }

  const results = []
  for (const name of orderedNames) {
    const wordScenario = wordScenarios.get(name)
    const wpsScenario = wpsScenarios.get(name)
    if (!wordScenario || !wpsScenario) {
      const missingSide = wordScenario ? "wps" : "word"
      console.log(`[FAIL] ${name}`)
      console.log(`       scenario missing on the ${missingSide} side`)
      results.push({ label: name, passed: false, failures: [`missing on ${missingSide}`] })
      continue
    }
    results.push(compareScenario(wordScenario, wpsScenario, options.verbose))
  }

  const passed = results.filter(result => result.passed).length
  const failed = results.length - passed
  const fieldCount = sumFieldCount(wordDump.scenarios)
  console.log(`[SUMMARY] scenarios=${results.length} passed=${passed} failed=${failed} wordFields=${fieldCount} wpsFields=${sumFieldCount(wpsDump.scenarios)}`)
  return failed === 0 ? 0 : 1
}

process.exitCode = main()
