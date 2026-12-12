#!/usr/bin/env node
/*
 * Banyan for WPS pre-release gate.
 *
 * Runs the release commands (lint, typecheck, build) and then checks the built
 * artifact as a user would receive it: bundle completeness (dist == release),
 * ribbon/handler/label/image consistency and the feature coverage matrix.
 * `--live` additionally runs the real
 * `npm run test:wps` suite (WPS + debug bridge) as the feature E2E gate.
 *
 * Usage:
 *   npm run verify:release
 *   npm run verify:release -- --live
 *
 * The static checks always run against `release/Banyan_<version>/` (the
 * directory the parent build syncs into the XPI), not only against `dist/`, so
 * a broken bundle cannot pass just because `dist/` happens to be stale.
 */
import { execSync } from "node:child_process"
import { createHash } from "node:crypto"
import fs from "node:fs"
import path from "node:path"
import process from "node:process"
import { fileURLToPath } from "node:url"
import { DOMParser } from "@xmldom/xmldom"

const ROOT = path.resolve(path.dirname(fileURLToPath(import.meta.url)), "..")
const LIVE = process.argv.includes("--live")
const DIST_DIR = path.join(ROOT, "dist")
const RELEASE_ROOT = path.join(ROOT, "release")
const DOCS_DEVELOPMENT = readRel("docs/DEVELOPMENT.md")

const stages = []
const checks = []

function readRel(relPath) {
  return fs.readFileSync(path.join(ROOT, relPath), "utf8")
}

function assert(condition, message) {
  if (!condition) {
    throw new Error(message)
  }
}

function formatMs(milliseconds) {
  return `${(milliseconds / 1000).toFixed(1)}s`
}

function recordStage(name, ok, detail) {
  stages.push({ name, ok, detail })
  console.log(`[${ok ? "PASS" : "FAIL"}] stage ${name}${detail ? `: ${detail}` : ""}`)
}

function runCommandStage(name, command) {
  console.log(`\n=== stage ${name}: ${command}`)
  const startedAt = Date.now()
  try {
    execSync(command, { cwd: ROOT, stdio: "inherit" })
    recordStage(name, true, formatMs(Date.now() - startedAt))
    return true
  }
  catch (error) {
    const status = error?.status === undefined ? "" : ` (exit ${error.status})`
    recordStage(name, false, `command failed${status}`)
    return false
  }
}

function runCheck(group, name, callback) {
  try {
    const detail = callback()
    checks.push({ group, name, ok: true, detail })
    console.log(`[PASS] ${group}: ${name}${detail ? ` — ${detail}` : ""}`)
    return true
  }
  catch (error) {
    const message = error instanceof Error ? error.message : String(error)
    checks.push({ group, name, ok: false, detail: message })
    console.log(`[FAIL] ${group}: ${name} — ${message}`)
    return false
  }
}

// --- generic filesystem helpers -------------------------------------------

function exists(relPath) {
  return fs.existsSync(path.join(ROOT, relPath))
}

function walkFiles(absDir, relativeDir = "") {
  const entries = fs.readdirSync(path.join(absDir, relativeDir), { withFileTypes: true })
  const files = []
  for (const entry of entries) {
    const nextRelative = relativeDir ? `${relativeDir}/${entry.name}` : entry.name
    if (entry.isDirectory()) {
      files.push(...walkFiles(absDir, nextRelative))
      continue
    }
    if (entry.isFile()) {
      files.push(nextRelative.replaceAll("\\", "/"))
    }
  }
  return files.sort()
}

function sha256(absPath) {
  return createHash("sha256").update(fs.readFileSync(absPath)).digest("hex")
}

function compareTrees(leftDir, rightDir) {
  const leftFiles = walkFiles(leftDir)
  const rightFiles = walkFiles(rightDir)
  const leftSet = new Set(leftFiles)
  const rightSet = new Set(rightFiles)
  const missing = leftFiles.filter(fileName => !rightSet.has(fileName))
  const extra = rightFiles.filter(fileName => !leftSet.has(fileName))
  const changed = leftFiles.filter(fileName =>
    rightSet.has(fileName)
    && sha256(path.join(leftDir, fileName)) !== sha256(path.join(rightDir, fileName)),
  )
  return { leftFiles, rightFiles, missing, extra, changed }
}

// --- source parsing helpers -----------------------------------------------

function parseXml(xmlText) {
  return new DOMParser().parseFromString(xmlText, "text/xml")
}

function textOfFirstElement(doc, tagName) {
  return doc.getElementsByTagName(tagName)[0]?.textContent?.trim() ?? ""
}

/** Return the source between `startNeedle` and `endNeedle`. */
function sliceBetween(source, startNeedle, endNeedle) {
  const start = source.indexOf(startNeedle)
  assert(start >= 0, `source is missing "${startNeedle}"`)
  const end = source.indexOf(endNeedle, start)
  assert(end > start, `source is missing "${endNeedle}" after "${startNeedle}"`)
  return source.slice(start, end)
}

/** Return the source of the object literal assigned to `name` (quote-aware brace matching). */
function extractObjectLiteral(source, name) {
  const start = source.indexOf(`const ${name} = {`)
  assert(start >= 0, `source is missing "const ${name} = {"`)
  let depth = 0
  let quote = ""
  for (let index = source.indexOf("{", start); index < source.length; index += 1) {
    const char = source[index]
    if (quote) {
      if (char === "\\") {
        index += 1
      }
      else if (char === quote) {
        quote = ""
      }
      continue
    }
    if (char === "\"" || char === "'" || char === "`") {
      quote = char
      continue
    }
    if (char === "{") {
      depth += 1
      continue
    }
    if (char === "}") {
      depth -= 1
      if (depth === 0) {
        return source.slice(source.indexOf("{", start), index + 1)
      }
    }
  }
  throw new Error(`unterminated object literal: ${name}`)
}

function extractLabelMap(source, name) {
  const body = extractObjectLiteral(source, name)
  const labels = new Map()
  for (const match of body.matchAll(/^\s*(\w+)\s*:\s*"((?:\\.|[^"\\])*)"\s*,?/gm)) {
    labels.set(match[1], match[2])
  }
  return labels
}

function extractSwitchCases(sourceSlice) {
  return [...sourceSlice.matchAll(/case\s+"([^"]+)"\s*:/g)].map(match => match[1])
}

function extractStringArray(source, name) {
  const match = source.match(new RegExp(`const ${name} = \\[([\\s\\S]*?)\\]`))
  assert(match, `source is missing "const ${name} = ["`)
  return [...match[1].matchAll(/"([^"]+)"/g)].map(item => item[1])
}


// --- feature matrix -------------------------------------------------------
//
// Every user-facing Ribbon entry must appear here with either a test file that
// exercises it or an explicitly documented live-test command (asserted against
// docs/DEVELOPMENT.md). The dev-only debug button is excluded by design.
const DEV_ONLY_CONTROL = "btnDebugFieldData"
const FEATURES = [
  {
    id: "intext-citation",
    title: "In-text citation",
    control: "btnCitation",
    tests: ["citation.test.ts"],
  },
  {
    id: "footnote-citation",
    title: "Footnote citation",
    control: "btnCitation",
    tests: ["citation.test.ts"],
  },
  {
    id: "endnote-citation",
    title: "Endnote citation",
    control: "btnCitation",
    tests: ["endnote.test.ts", "endnote-scenarios.test.ts"],
  },
  {
    id: "bibliography",
    title: "Bibliography",
    control: "btnBibliography",
    tests: ["bibliography.test.ts"],
  },
  {
    id: "chapter-break",
    title: "Chapter break",
    control: "btnChapterBreak",
    tests: ["endnote.test.ts", "endnote-scenarios.test.ts"],
    live: "npx wps-bridge click btnChapterBreak",
  },
  {
    id: "refresh",
    title: "Refresh",
    control: "btnRefresh",
    tests: ["refresh.test.ts", "refresh-report.test.ts"],
  },
  {
    id: "convert",
    title: "Convert Zotero fields",
    control: "btnConvert",
    live: "npx wps-bridge click btnConvert",
  },
  {
    id: "finalize",
    title: "Finalize",
    control: "btnUnlink",
    live: "npx wps-bridge click btnUnlink",
  },
  {
    id: "settings",
    title: "Preferences dialog",
    control: "btnSettings",
    tests: ["refresh-report.test.ts"],
    live: "npx wps-bridge click btnSettings",
  },
  {
    id: "taskpane",
    title: "Citation pane",
    control: "btnCitationPane",
    live: "npx wps-bridge click btnCitationPane",
  },
  {
    id: "dark-theme",
    title: "Dark theme",
    control: "btnDarkTheme",
    live: "npx wps-bridge click btnDarkTheme",
  },
]

function formatFeatureMatrix() {
  const lines = [
    "| feature | ribbon control | automated coverage | live E2E command |",
    "| --- | --- | --- | --- |",
    ...FEATURES.map((feature) => {
      const tests = feature.tests?.join(", ") ?? "—"
      const live = feature.live ? `\`${feature.live}\`` : "`npm run test:wps` (suite)"
      return `| ${feature.title} | ${feature.control ?? "— (absent by design)"} | ${tests} | ${live} |`
    }),
  ]
  return lines.join("\n")
}

// --- static checks --------------------------------------------------------

function checkVersionAndBundleName() {
  const pkg = JSON.parse(readRel("package.json"))
  assert(/^\d+\.\d+\.\d+$/.test(pkg.version), `package.json version is not semver: ${pkg.version}`)

  const lock = JSON.parse(readRel("package-lock.json"))
  assert(
    lock.version === pkg.version && lock.packages?.[""]?.version === pkg.version,
    `package-lock.json is out of sync with package.json (${lock.version}/${lock.packages?.[""]?.version} != ${pkg.version})`,
  )

  // WPS JsPlugin manifests declare the JSAPI version, not the add-in version
  // (see build.js); the release directory + package.json are the version source.
  const manifest = parseXml(readRel("public/manifest.xml"))
  const manifestName = textOfFirstElement(manifest, "Name")
  const apiVersion = textOfFirstElement(manifest, "ApiVersion")
  assert(manifestName.length > 0, "public/manifest.xml is missing <Name>")
  assert(/^\d+\.\d+\.\d+$/.test(apiVersion), `public/manifest.xml has an invalid <ApiVersion>: ${apiVersion}`)

  const releaseDirs = fs.readdirSync(RELEASE_ROOT, { withFileTypes: true })
    .filter(entry => entry.isDirectory())
    .map(entry => entry.name)
    .sort()
  assert(releaseDirs.length === 1, `release/ must contain exactly one bundle, found: ${releaseDirs.join(", ") || "(none)"}`)
  const expectedDir = `${manifestName}_${pkg.version}`
  assert(
    releaseDirs[0] === expectedDir,
    `release bundle directory is ${releaseDirs[0]}, expected ${expectedDir}`,
  )
  return `v${pkg.version} -> release/${releaseDirs[0]}`
}

function checkPublicFilesCopied() {
  const publicFiles = walkFiles(path.join(ROOT, "public"))
  assert(publicFiles.includes("manifest.xml"), "public/manifest.xml is missing")
  assert(publicFiles.includes("ribbon.xml"), "public/ribbon.xml is missing")
  const releaseDir = findReleaseDir()
  for (const fileName of publicFiles) {
    const releasePath = path.join(releaseDir, fileName)
    assert(fs.existsSync(releasePath), `release bundle is missing public file: ${fileName}`)
    assert(
      sha256(path.join(ROOT, "public", fileName)) === sha256(releasePath),
      `release bundle public file differs from public/: ${fileName}`,
    )
  }
  return `${publicFiles.length} public files copied`
}

function findReleaseDir() {
  const dirs = fs.readdirSync(RELEASE_ROOT, { withFileTypes: true })
    .filter(entry => entry.isDirectory())
    .map(entry => path.join(RELEASE_ROOT, entry.name))
  assert(dirs.length === 1, `expected exactly one release bundle, found ${dirs.length}`)
  return dirs[0]
}

function checkDistMatchesRelease() {
  const releaseDir = findReleaseDir()
  const { leftFiles, missing, extra, changed } = compareTrees(DIST_DIR, releaseDir)
  assert(missing.length === 0, `release bundle is missing dist files: ${missing.slice(0, 10).join(", ")}`)
  assert(extra.length === 0, `release bundle has files not in dist: ${extra.slice(0, 10).join(", ")}`)
  assert(changed.length === 0, `release bundle files differ from dist: ${changed.slice(0, 10).join(", ")}`)
  return `${leftFiles.length} files byte-identical`
}

function checkRequiredEntryFiles() {
  const releaseDir = findReleaseDir()
  const required = [
    "index.html",
    "manifest.xml",
    "ribbon.xml",
    "ui/preference.html",
    "ui/taskpane.html",
  ]
  for (const fileName of required) {
    assert(fs.existsSync(path.join(DIST_DIR, fileName)), `dist is missing required file: ${fileName}`)
    assert(fs.existsSync(path.join(releaseDir, fileName)), `release bundle is missing required file: ${fileName}`)
  }
  // The settings dialog / citation pane are loaded in production from these
  // pages; verify their scripts resolve inside the bundle as well.
  for (const fileName of ["ui/preference.html", "ui/taskpane.html"]) {
    const html = fs.readFileSync(path.join(releaseDir, fileName), "utf8")
    assert(/<script\b[^>]*\bsrc="\.\/[^"]+"/.test(html), `${fileName} does not reference a bundled script`)
  }
  return required.join(", ")
}

function resolveBundleReference(fromFile, reference) {
  return path.posix.normalize(path.posix.join(path.posix.dirname(fromFile), reference))
}

/** Relative local references of an HTML page, resolved against the page directory. */
function collectHtmlReferences(fileName) {
  const html = fs.readFileSync(path.join(ROOT, "dist", fileName), "utf8")
  const references = []
  for (const match of html.matchAll(/(?:src|href)\s*=\s*"([^"]+)"/g)) {
    const reference = match[1]
    if (/^(?:[a-z][a-z0-9+.-]*:|\/\/|#|data:)/i.test(reference)) {
      continue
    }
    references.push(resolveBundleReference(fileName, reference))
  }
  return references
}

/**
 * Static sub-resource references of a built JS file.
 *
 * Production code builds URLs against the add-in entry page (`window.location`),
 * so `assets/...` and `ui/...` are bundle-root relative; explicit `./` and
 * `../` references are relative to the script itself. Template-literal fragments
 * (for example `../${path}`) are dynamic and skipped.
 */
function collectJsReferences(fileName) {
  const source = fs.readFileSync(path.join(ROOT, "dist", fileName), "utf8")
  const references = []
  for (const match of source.matchAll(/["'`]([^"'`\s<>]+?\.(?:html|js|css|svg|png|woff2?))["'`]/g)) {
    const reference = match[1]
    if (reference.includes("${")) {
      continue
    }
    if (reference.startsWith("./") || reference.startsWith("../")) {
      references.push(resolveBundleReference(fileName, reference))
      continue
    }
    if (reference.startsWith("assets/") || reference.startsWith("ui/")) {
      references.push(path.posix.normalize(reference))
    }
  }
  return references
}

function checkReferencesResolve() {
  const releaseDir = findReleaseDir()
  const distFiles = walkFiles(DIST_DIR)
  const htmlFiles = distFiles.filter(fileName => fileName.endsWith(".html"))
  const jsFiles = distFiles.filter(fileName => fileName.endsWith(".js"))
  const references = new Map()
  for (const fileName of htmlFiles) {
    for (const target of collectHtmlReferences(fileName)) {
      references.set(target, `${fileName} -> ${target}`)
    }
  }
  for (const fileName of jsFiles) {
    for (const target of collectJsReferences(fileName)) {
      references.set(target, `${fileName} -> ${target}`)
    }
  }
  const missing = []
  for (const [target, origin] of references) {
    if (target.startsWith("..")) {
      missing.push(`${origin} (escapes the bundle)`)
      continue
    }
    if (!fs.existsSync(path.join(DIST_DIR, target))) {
      missing.push(origin)
      continue
    }
    if (!fs.existsSync(path.join(releaseDir, target))) {
      missing.push(`${origin} (missing from release bundle)`)
    }
  }
  assert(missing.length === 0, `unresolved bundle references: ${missing.slice(0, 10).join("; ")}`)
  return `${references.size} references resolve`
}

function checkNoDevArtifacts() {
  const releaseDir = findReleaseDir()
  const files = walkFiles(releaseDir)
  const allowedExtensions = new Set([".html", ".js", ".xml", ".svg", ".css", ".png", ".jpg", ".woff", ".woff2"])
  const forbiddenSegments = ["node_modules", "src", "test", "dev", "internal"]
  for (const fileName of files) {
    const extension = path.posix.extname(fileName).toLowerCase()
    assert(allowedExtensions.has(extension), `release bundle contains an unexpected file: ${fileName}`)
    for (const segment of forbiddenSegments) {
      assert(
        !fileName.split("/").includes(segment),
        `release bundle contains a source/dev path: ${fileName}`,
      )
    }
    assert(!/\.(?:map|ts|tsx|mjs|cjs|log)$/i.test(fileName), `release bundle contains a dev artifact: ${fileName}`)
    assert(!/(?:^|\/)\.[^/]+$/.test(fileName), `release bundle contains a dotfile: ${fileName}`)
    assert(fs.statSync(path.join(releaseDir, fileName)).size > 0, `release bundle contains an empty file: ${fileName}`)
  }
  return `${files.length} files, no dev artifacts`
}

function checkNoDesktopLogWriters() {
  const releaseDir = findReleaseDir()
  const jsFiles = walkFiles(releaseDir).filter(fileName => fileName.endsWith(".js"))
  const forbidden = [
    "Banyan-for-WPS-debug.log",
    "Banyan-for-WPS-performance.log",
    "GetDesktopPath",
  ]
  for (const fileName of jsFiles) {
    const content = fs.readFileSync(path.join(releaseDir, fileName), "utf8")
    for (const needle of forbidden) {
      assert(
        !content.includes(needle),
        `release bundle contains desktop logging code (${needle}) in ${fileName}`,
      )
    }
  }
  return `${jsFiles.length} JS files, no desktop log writer`
}

function checkRibbonConsistency() {
  const ribbonDoc = parseXml(readRel("public/ribbon.xml"))
  const controlElements = [
    ...Array.from(ribbonDoc.getElementsByTagName("button")),
    ...Array.from(ribbonDoc.getElementsByTagName("toggleButton")),
  ]
  assert(controlElements.length > 0, "public/ribbon.xml declares no controls")
  const controls = controlElements.map((element) => {
    const id = element.getAttribute("id")
    assert(id, "a ribbon control is missing its id")
    return {
      id,
      onAction: element.getAttribute("onAction"),
      getLabel: element.getAttribute("getLabel"),
      getImage: element.getAttribute("getImage"),
      getVisible: element.getAttribute("getVisible"),
    }
  })
  const controlIds = controls.map(control => control.id)
  assert(new Set(controlIds).size === controlIds.length, "public/ribbon.xml declares duplicate control ids")

  const source = readRel("src/modules/ribbon.ts")
  const onActionCases = extractSwitchCases(sliceBetween(source, "function OnAction", "function ensureThemeModeInitialized"))
  const imageCases = extractSwitchCases(sliceBetween(source, "function OnGetImage", "function OnGetPressed"))
  const zhLabels = extractLabelMap(source, "LABELS_ZH")
  const enLabels = extractLabelMap(source, "LABELS_EN")
  const iconIds = extractStringArray(source, "ICON_BUTTON_IDS")
  const imageSection = sliceBetween(source, "function OnGetImage", "function OnGetPressed")
  const imagePaths = [...imageSection.matchAll(/"(assets\/[A-Za-z0-9._-]+\.svg)"/g)].map(match => match[1])

  assert(
    new Set(onActionCases).size === onActionCases.length,
    "OnAction has duplicate cases",
  )
  assert(
    [...onActionCases].sort().join() === [...controlIds].sort().join(),
    `OnAction cases do not match ribbon controls (controls: ${controlIds.join(", ")}; cases: ${onActionCases.join(", ")})`,
  )
  for (const control of controls) {
    assert(control.onAction === "OnAction", `${control.id} does not route to OnAction`)
    assert(control.getLabel === "OnGetLabel", `${control.id} does not use OnGetLabel`)
    assert(control.getVisible === "OnGetVisible", `${control.id} does not use OnGetVisible`)
  }

  assert(
    [...zhLabels.keys()].sort().join() === [...controlIds].sort().join(),
    `LABELS_ZH does not cover ribbon controls (${[...zhLabels.keys()].join(", ")})`,
  )
  assert(
    [...enLabels.keys()].sort().join() === [...zhLabels.keys()].sort().join(),
    "LABELS_EN and LABELS_ZH declare different control ids",
  )
  for (const [id, label] of zhLabels) {
    assert(label.trim().length > 0, `LABELS_ZH.${id} is empty`)
    assert(label !== id, `LABELS_ZH.${id} is not translated`)
  }
  for (const [id, label] of enLabels) {
    assert(label.trim().length > 0, `LABELS_EN.${id} is empty`)
    assert(label !== id, `LABELS_EN.${id} is not translated`)
  }

  const imageControls = controls.filter(control => control.getImage !== null).map(control => control.id)
  assert(
    [...imageCases].sort().join() === [...imageControls].sort().join(),
    `OnGetImage cases do not match image controls (controls: ${imageControls.join(", ")}; cases: ${imageCases.join(", ")})`,
  )
  assert(
    [...iconIds].sort().join() === [...imageControls].sort().join(),
    `ICON_BUTTON_IDS does not match image controls (${iconIds.join(", ")})`,
  )
  for (const assetPath of new Set(imagePaths)) {
    assert(exists(`public/${assetPath}`), `OnGetImage returns a missing asset: ${assetPath}`)
    assert(fs.existsSync(path.join(findReleaseDir(), assetPath)), `release bundle is missing ribbon image: ${assetPath}`)
  }
  assert(
    zhLabels.get(DEV_ONLY_CONTROL)?.length > 0 && enLabels.get(DEV_ONLY_CONTROL)?.length > 0,
    `${DEV_ONLY_CONTROL} has no label translation`,
  )
  assert(controls.find(control => control.id === DEV_ONLY_CONTROL)?.getImage === null, `${DEV_ONLY_CONTROL} must stay image-less (dev-only entry)`)
  const visibleSection = sliceBetween(source, "function OnGetVisible", "// 向 WPS Ribbon 运行时暴露回调")
  assert(
    /btnDebugFieldData[\s\S]*?import\.meta\.env\.DEV/.test(visibleSection),
    `${DEV_ONLY_CONTROL} is not hidden outside development builds`,
  )
  for (const handler of ["OnAddinLoad", "OnGetLabel", "OnAction", "OnGetImage", "OnGetPressed", "OnGetVisible"]) {
    assert(source.includes(`${handler},`), `ribbon.ts does not export ${handler}`)
  }
  return `${controlIds.length} controls, ${imageControls.length} images, zh/en labels`
}

function checkFeatureCoverage() {
  const ribbonDoc = parseXml(readRel("public/ribbon.xml"))
  const controlIds = [
    ...Array.from(ribbonDoc.getElementsByTagName("button")),
    ...Array.from(ribbonDoc.getElementsByTagName("toggleButton")),
  ].map(element => element.getAttribute("id"))
  const userControls = controlIds.filter(id => id !== DEV_ONLY_CONTROL)

  const claimed = new Set(FEATURES.flatMap(feature => (feature.control ? [feature.control] : [])))
  const unclaimed = userControls.filter(id => !claimed.has(id))
  assert(unclaimed.length === 0, `ribbon entries missing from the feature matrix: ${unclaimed.join(", ")}`)
  for (const control of claimed) {
    assert(controlIds.includes(control), `feature matrix references an unknown ribbon control: ${control}`)
  }

  const testDir = path.join(ROOT, "test")
  for (const feature of FEATURES) {
    const tests = feature.tests ?? []
    const live = feature.live ?? ""
    assert(tests.length > 0 || live.length > 0, `feature "${feature.id}" has neither test coverage nor a live command`)
    for (const fileName of tests) {
      const testPath = path.join(testDir, fileName)
      assert(fs.existsSync(testPath), `feature "${feature.id}" references a missing test file: ${fileName}`)
      const source = fs.readFileSync(testPath, "utf8")
      assert(/context\.test\(/.test(source), `feature "${feature.id}" test file has no cases: ${fileName}`)
    }
    if (live) {
      assert(
        DOCS_DEVELOPMENT.includes(live),
        `feature "${feature.id}" live command is not documented in docs/DEVELOPMENT.md: ${live}`,
      )
    }
  }

  assert(
    DOCS_DEVELOPMENT.includes("npm run verify:release"),
    "the release gate is not documented in docs/DEVELOPMENT.md",
  )
  assert(
    DOCS_DEVELOPMENT.includes("npm run test:wps"),
    "the live E2E suite is not documented in docs/DEVELOPMENT.md",
  )
  console.log("\nFeature coverage matrix:\n")
  console.log(formatFeatureMatrix())
  return `${FEATURES.length} features covered`
}

// --- live stage -----------------------------------------------------------

function runLiveStage() {
  console.log("\n=== stage live: npm run test:wps (real WPS + wps-js-addin-debug-bridge) ===")
  const startedAt = Date.now()
  try {
    const output = execSync("npm run test:wps", {
      cwd: ROOT,
      encoding: "utf8",
      timeout: 900_000,
      maxBuffer: 32 * 1024 * 1024,
    })
    const summary = output.match(/tests=(\d+)\s+passed=(\d+)\s+failed=(\d+)/)
    assert(summary, "test:wps did not print a tests=/passed=/failed= summary")
    const [, total, passed, failed] = summary
    assert(Number(failed) === 0, `test:wps reported ${failed} failing test(s)`)
    assert(Number(total) === Number(passed), `test:wps passed ${passed}/${total}`)
    console.log(summary[0])
    recordStage("live", true, `${passed}/${total} passed in ${formatMs(Date.now() - startedAt)}`)
    return true
  }
  catch (error) {
    const detail = error instanceof Error ? error.message : String(error)
    const output = `${error?.stdout ?? ""}`
    const summary = output.match(/tests=(\d+)\s+passed=(\d+)\s+failed=(\d+)/)
    const tail = `${error?.stdout ?? ""}${error?.stderr ?? ""}`
      .split("\n")
      .filter(line => /\[(?:FAIL|SUMMARY|ERROR)\]|failed=|error/i.test(line))
      .slice(-8)
      .join("\n")
    recordStage("live", false, summary ? summary[0] : detail)
    if (tail) {
      console.log(tail)
    }
    return false
  }
}

// --- main -----------------------------------------------------------------

function main() {
  console.log("Banyan for WPS release gate")
  console.log(`root: ${ROOT}`)
  console.log(`mode: ${LIVE ? "static + live E2E" : "static (pass --live to run the WPS E2E suite)"}\n`)

  let commandsOk = true
  commandsOk = runCommandStage("lint", "npm run lint:check") && commandsOk
  commandsOk = runCommandStage("typecheck", "npx tsc --noEmit") && commandsOk
  commandsOk = runCommandStage("build", "npm run build") && commandsOk

  if (!commandsOk) {
    console.log("\nGATE FAIL: release commands failed; artifact checks were not run.")
    process.exitCode = 1
    return
  }

  console.log("\n=== stage artifacts ===")
  let checksOk = true
  checksOk = runCheck("version", "version and release directory agree", checkVersionAndBundleName) && checksOk
  checksOk = runCheck("artifacts", "public files are copied into the bundle", checkPublicFilesCopied) && checksOk
  checksOk = runCheck("artifacts", "dist and release bundle are byte-identical", checkDistMatchesRelease) && checksOk
  checksOk = runCheck("artifacts", "required entry files exist (settings/citation pane included)", checkRequiredEntryFiles) && checksOk
  checksOk = runCheck("artifacts", "every html/js sub-resource reference resolves", checkReferencesResolve) && checksOk
  checksOk = runCheck("artifacts", "no dev-only or debug artifacts in release", checkNoDevArtifacts) && checksOk
  checksOk = runCheck("artifacts", "release bundle cannot write Desktop logs", checkNoDesktopLogWriters) && checksOk
  checksOk = runCheck("ribbon", "controls, handlers, labels and images agree", checkRibbonConsistency) && checksOk
  checksOk = runCheck("features", "feature coverage matrix is complete", checkFeatureCoverage) && checksOk

  let liveOk = true
  if (LIVE) {
    liveOk = runLiveStage() && liveOk
  }

  const failedChecks = checks.filter(check => !check.ok)
  const knownBugs = checks
    .filter(check => !check.ok && /UI HTML|ui\/preference\.html|ui\/taskpane\.html/i.test(check.detail ?? ""))
    .length

  console.log("\n=== gate summary ===")
  for (const stage of stages) {
    console.log(`${stage.ok ? "PASS" : "FAIL"} ${stage.name}${stage.detail ? `: ${stage.detail}` : ""}`)
  }
  if (failedChecks.length > 0) {
    console.log(`failed checks: ${failedChecks.length}`)
    if (knownBugs > 0) {
      console.log("hint: UI HTML pages missing from the bundle are a release blocker, not a gate bug.")
    }
  }
  const ok = commandsOk && checksOk && liveOk
  console.log(ok ? "\nGATE PASS" : "\nGATE FAIL")
  process.exitCode = ok ? 0 : 1
}

main()
