/**
 * Refresh action reporting and document item decisions (V3).
 *
 * `/refresh` is mocked at the page level: no backend or modal prompt is needed.
 * These tests pin the aggregation contract (one report/prompt per user action,
 * not per chapter), non-blocking warning recording, the `source.decisions`
 * round trip and the style-change failure path used by the settings dialog.
 */
import type { IntextCitation } from "../src/typings/style"
import {
  collectDocumentContexts,
  getLastRefreshWarnings,
  refresh,
  refreshForStyleChange,
  runRefreshAction,
} from "../src/modules/refresh"
import { savePreference, type Preference, type PrefStyle } from "../src/modules/preference"
import { getSourceDecisions, setSourceDecision, withPreservedSourceDecisions } from "../src/utils/decisions"
import { isIntextCitation, readFieldData } from "../src/utils/field"
import { resetZoteroPortForTests } from "../src/utils/http"
import { withOperationLock } from "../src/utils/operation-lock"
import { assert, type TestContext } from "./framework"
import {
  getDocumentEnd,
  insertRawIntextField,
  makeIntextCitation,
  resetTestDocument,
} from "./fixtures"

const MODULE = "refresh-report"
const DECISION_URI = "zotero://select/library/items/DECISION0001"

type RefreshMockHandler = (url: string, call: number, init: RequestInit | undefined) => Promise<Response>

type MockFetch = {
  calls: string[]
  restore: () => void
}

function installMockFetch(handler: RefreshMockHandler): MockFetch {
  const originalFetch = window.fetch
  const calls: string[] = []
  const mocked: typeof fetch = async (input, init) => {
    const url = typeof input === "string"
      ? input
      : input instanceof URL ? input.toString() : input.url
    if (!url.includes("/banyan/")) {
      return originalFetch(input as never, init as never)
    }
    calls.push(url)
    return handler(url, calls.length, init)
  }
  window.fetch = mocked
  return {
    calls,
    restore: () => {
      window.fetch = originalFetch
    },
  }
}

function refreshSuccessResponse(init: RequestInit | undefined, contentText: string, warnings?: unknown[]): Response {
  const body = JSON.parse(String(init?.body ?? "{}")) as {
    contexts?: Array<{ id?: string, cites?: unknown[], params?: unknown }>
  }
  const contexts = Array.isArray(body.contexts) ? body.contexts : []
  const data: Record<string, unknown> = {
    citations: contexts.map((context) => ({
      id: context.id,
      type: "intext-citation",
      source: {
        cites: Array.isArray(context.cites) ? context.cites : [],
        params: context.params ?? {},
      },
      content: { text: contentText, marks: [] },
    })),
    bibliography: [],
  }
  if (warnings) {
    data.warnings = warnings
  }
  return new Response(JSON.stringify({ ok: true, data }), {
    status: 200,
    headers: { "Content-Type": "application/json" },
  })
}

function refreshBusyResponse(): Response {
  return new Response(JSON.stringify({
    ok: false,
    error: {
      code: "http_409",
      message: "Another refresh is already running for this document; retry when it finishes",
    },
  }), {
    status: 409,
    headers: { "Content-Type": "application/json" },
  })
}

function makePreference(style: PrefStyle): Preference {
  return {
    syncItems: false,
    refreshAll: true,
    noteType: "auto",
    style,
    bibliographyTitleStyle: "Banyan Test Bibliography Title",
    bibliographyEntryStyle: "Banyan Test Bibliography Entry",
  }
}

const INTEXT_STYLE: PrefStyle = {
  id: "refresh-report-intext-style",
  title: "Refresh Report In-text Style",
  citationType: "intext-citation",
  options: {},
}

function selectDocumentEnd(): void {
  getDocumentEnd().Select()
}

function warningFor(contextId: string): Record<string, string> {
  return {
    code: "inaccessible-item",
    contextId,
    uri: "zotero://select/library/items/MISSING0001",
    reason: "deleted",
  }
}

export async function runRefreshReportTests(context: TestContext): Promise<void> {
  await context.test(MODULE, "refresh failures aggregate into one action report", async () => {
    const mock = installMockFetch(async () => refreshBusyResponse())
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      await savePreference(makePreference(INTEXT_STYLE))
      insertRawIntextField(makeIntextCitation("aggregate-1", "plain"))
      selectDocumentEnd()

      // One user action that issues two chapter requests; both fail with 409.
      const outcome = await runRefreshAction(async () => {
        await refresh(wps.ActiveDocument.Content)
        selectDocumentEnd()
        await refresh(wps.ActiveDocument.Content)
      }, { present: false })

      assert.equal(mock.calls.length, 2)
      assert.equal(outcome.report.failedRequests, 2)
      // Same code is deduplicated, so one prompt covers both requests.
      assert.equal(outcome.report.failures.length, 1)
      assert.equal(outcome.report.failures[0].code, "http_409")
      assert.ok(outcome.report.failures[0].message.length > 0)
      assert.equal(outcome.report.cancelled, false)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  await context.test(MODULE, "many failed requests still produce one report entry", async () => {
    const mock = installMockFetch(async () => refreshBusyResponse())
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      await savePreference(makePreference(INTEXT_STYLE))
      insertRawIntextField(makeIntextCitation("aggregate-many", "plain"))
      selectDocumentEnd()

      const requests = 20
      const outcome = await runRefreshAction(async () => {
        for (let i = 0; i < requests; i += 1) {
          selectDocumentEnd()
          await refresh(wps.ActiveDocument.Content)
        }
      }, { present: false })

      assert.equal(mock.calls.length, requests)
      assert.equal(outcome.report.failedRequests, requests)
      assert.equal(outcome.report.failures.length, 1)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  await context.test(MODULE, "warnings are merged non-blocking", async () => {
    const mock = installMockFetch(async (_url, call, init) =>
      refreshSuccessResponse(init, `WARNED ${call}`, [warningFor("warning-context-1")]))
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      await savePreference(makePreference(INTEXT_STYLE))
      const field = insertRawIntextField(makeIntextCitation("warning-1", "plain"))
      selectDocumentEnd()

      const previousStatusBar = String((Application as unknown as { StatusBar?: unknown }).StatusBar ?? "")
      // present defaults to true: warnings must not alert, only annotate.
      const outcome = await runRefreshAction(async () => {
        await refresh(wps.ActiveDocument.Content)
      })

      assert.equal(outcome.report.failedRequests, 0)
      assert.equal(outcome.report.warnings.length, 1)
      assert.equal(outcome.report.warnings[0].uri, warningFor("warning-context-1").uri)
      assert.equal(getLastRefreshWarnings().length, 1)
      assert.equal(isIntextCitation(readFieldData(field)), true)

      // A second request carrying the same warning must not duplicate it.
      const secondOutcome = await runRefreshAction(async () => {
        selectDocumentEnd()
        await refresh(wps.ActiveDocument.Content)
      })
      assert.equal(secondOutcome.report.warnings.length, 1)
      assert.equal(getLastRefreshWarnings().length, 1)
      try {
        Application.StatusBar = previousStatusBar
      }
      catch {
        // restore is best-effort
      }
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  await context.test(MODULE, "decisions round trip through context and source", async () => {
    let capturedDecisions: unknown
    let capturedContext: { decisions?: unknown, params?: unknown } | null = null
    const mock = installMockFetch(async (_url, _call, init) => {
      const body = JSON.parse(String(init?.body ?? "{}")) as {
        contexts?: Array<{ decisions?: unknown, params?: unknown }>
      }
      capturedContext = Array.isArray(body.contexts) && body.contexts.length > 0 ? body.contexts[0] : null
      capturedDecisions = capturedContext?.decisions
      // The response intentionally drops `decisions` (like an older backend / a
      // /citation-style source replacement) and changes content so the write
      // path really runs.
      return refreshSuccessResponse(init, "MOCKED BY REFRESH")
    })
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      await savePreference(makePreference(INTEXT_STYLE))
      const base = makeIntextCitation("decision-1", "plain")
      const withDecisions: IntextCitation = {
        ...base,
        source: setSourceDecision(base.source, DECISION_URI, "ignored"),
      }
      const field = insertRawIntextField(withDecisions)
      selectDocumentEnd()

      // The document item check uses the same context rules as refresh.
      const contexts = collectDocumentContexts()
      assert.equal(contexts.length, 1)
      assert.deepEqual(contexts[0].decisions, { [DECISION_URI]: "ignored" })

      const outcome = await runRefreshAction(async () => {
        await refresh(wps.ActiveDocument.Content)
      }, { present: false })
      assert.equal(outcome.report.failedRequests, 0)

      // The context carries the decisions at the top level, not nested in source.
      assert.deepEqual(capturedDecisions, { [DECISION_URI]: "ignored" })
      assert.equal(capturedContext !== null, true)

      const stored = readFieldData<IntextCitation>(field)
      assert.ok(isIntextCitation(stored))
      assert.equal(stored.content.text, "MOCKED BY REFRESH")
      assert.deepEqual(getSourceDecisions(stored.source), { [DECISION_URI]: "ignored" })
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  await context.test(MODULE, "queued refresh actions both complete", async () => {
    let requestCount = 0
    const mock = installMockFetch(async (_url, _call, init) => {
      requestCount += 1
      // Slow the first answer down so the second action is provably queued.
      await new Promise((resolve) => setTimeout(resolve, 40))
      return refreshSuccessResponse(init, `QUEUED ${requestCount}`)
    })
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      await savePreference(makePreference(INTEXT_STYLE))
      insertRawIntextField(makeIntextCitation("queued-1", "plain"))
      selectDocumentEnd()

      const lockDoc = "refresh-report-queue-document"
      const first = withOperationLock(
        () => runRefreshAction(() => refresh(wps.ActiveDocument.Content), { present: false }),
        lockDoc,
        "refresh-1",
      )
      const second = withOperationLock(
        async () => {
          selectDocumentEnd()
          return runRefreshAction(() => refresh(wps.ActiveDocument.Content), { present: false })
        },
        lockDoc,
        "refresh-2",
      )

      const [firstOutcome, secondOutcome] = await Promise.all([first, second])
      // Neither click was dropped: both queued actions issued their request.
      assert.equal(mock.calls.length, 2)
      assert.equal(requestCount, 2)
      assert.equal(firstOutcome.report.failedRequests, 0)
      assert.equal(secondOutcome.report.failedRequests, 0)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  await context.test(MODULE, "style change refresh failure is reported to the settings dialog", async () => {
    const mock = installMockFetch(async () => refreshBusyResponse())
    try {
      resetTestDocument()
      resetZoteroPortForTests()
      const previousStyle = INTEXT_STYLE
      await savePreference(makePreference(previousStyle))
      insertRawIntextField(makeIntextCitation("style-change-1", "plain"))
      selectDocumentEnd()

      const nextStyle: PrefStyle = {
        id: "refresh-report-next-style",
        title: "Refresh Report Next Style",
        citationType: "intext-citation",
        options: {},
      }
      const result = await refreshForStyleChange(previousStyle, nextStyle)
      assert.equal(result.changed, false)
      assert.equal(result.report.failedRequests >= 1, true)
      assert.equal(result.report.failures[0].code, "http_409")
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
      resetTestDocument()
    }
  })

  // Strategy: decisions are merged at write-back with an object spread. Measure
  // that cost for a document with many citations; it must stay negligible next
  // to the host field writes themselves.
  await context.test(MODULE, "decisions merge cost", async () => {
    const count = 200
    const responses = Array.from({ length: count }, () => ({
      source: { cites: [], params: {} },
    }))
    const stored = Array.from({ length: count }, (_, index) => ({
      source: {
        cites: [],
        params: {},
        decisions: { [`zotero://select/library/items/ITEM${index}`]: "ignored" },
      },
    }))
    const iterations = 100
    const costMs = await context.measure(MODULE, "merge decisions on write-back", () => {
      for (let round = 0; round < iterations; round += 1) {
        for (let i = 0; i < count; i += 1) {
          const merged = withPreservedSourceDecisions(responses[i], stored[i])
          assert.equal(Object.keys(getSourceDecisions(merged.source) ?? {}).length, 1)
        }
      }
    }, { size: count, iterations, mode: "merge" })
    context.note(`refresh decisions merge: ${count} citations x ${iterations} rounds in ${costMs.toFixed(2)} ms`)
  })
}
