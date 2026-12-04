import {
  BanyanRequestError,
  DEFAULT_ZOTERO_PORT,
  FALLBACK_ZOTERO_PORT,
  describeRequestError,
  getBanyanApiBaseUrl,
  getZoteroApiBaseUrl,
  isRequestError,
  request,
  requestUnlisted,
  resetZoteroPortForTests,
} from "../src/utils/http"
import { assert, type TestContext } from "./framework"
import { getBackendStatus } from "./backend"

const MODULE = "http"
const WARM_REQUEST_COUNT = 4

type FetchHandler = (url: string, call: number) => Promise<Response>

type MockFetch = {
  calls: string[]
  restore: () => void
}

function installMockFetch(handler: FetchHandler): MockFetch {
  const originalFetch = window.fetch
  const calls: string[] = []
  const mocked: typeof fetch = async (input, init) => {
    const url = typeof input === "string"
      ? input
      : input instanceof URL ? input.toString() : input.url
    // Pass non-Banyan traffic through untouched: the debug bridge itself polls
    // the dev server with fetch, and swallowing those polls would stop its
    // heartbeat and count as extra request attempts.
    if (!url.includes("/banyan/")) {
      return originalFetch(input as never, init as never)
    }
    calls.push(url)
    return handler(url, calls.length)
  }
  window.fetch = mocked
  return {
    calls,
    restore: () => {
      window.fetch = originalFetch
    },
  }
}

function jsonResponse(body: unknown, status = 200): Response {
  return new Response(JSON.stringify(body), {
    status,
    headers: { "Content-Type": "application/json" },
  })
}

async function captureError(run: () => Promise<unknown>): Promise<unknown> {
  try {
    await run()
    return null
  }
  catch (error) {
    return error
  }
}

function portOf(url: string): string {
  const match = url.match(/127\.0\.0\.1:(\d+)\//)
  return match ? match[1] : ""
}

function delay(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds))
}

function makeRefreshPayload(contextCount: number): string {
  const contexts = Array.from({ length: contextCount }, (_, index) => ({
    id: `payload-context-${index}`,
    type: "intext-citation",
    source: {
      cites: [{ item: { id: `item-${index}`, title: "A representative cached item title" } }],
      params: { locator: "37" },
    },
    content: { text: "(Zhang, 2020, p. 37)", marks: [] },
  }))
  return JSON.stringify({
    ok: true,
    data: {
      citations: contexts.map((context) => ({
        id: context.id,
        type: "intext-citation",
        source: context.source,
        content: context.content,
      })),
      bibliography: [],
    },
  })
}

export async function runHttpTests(context: TestContext): Promise<void> {
  await context.test(MODULE, "API base URLs", () => {
    assert.ok(getZoteroApiBaseUrl().endsWith("/api/"))
    assert.ok(getBanyanApiBaseUrl().endsWith("/banyan"))
  })

  // 依赖 Banyan 后端（Zotero 23119 / 调试 23124）。后端缺失时 request() 会抛出
  // BanyanRequestError（不再弹宿主模态提示），因此先用 test/backend.ts 的探测结果
  // 跳过，并在报告里留下提示。
  await context.test(MODULE, "backend hello endpoint", async () => {
    const backend = getBackendStatus()
    if (!backend.available) {
      context.note("backend unavailable; skipped live hello endpoint test (start Banyan backend first)")
      return
    }
    let response: string | null = null
    await context.measure(MODULE, "hello first request", async () => {
      response = await request("hello", undefined as never)
    }, { iterations: 1, mode: "production-path" })
    assert.equal(response, "Hello from Banyan server!")

    await context.measure(MODULE, "hello warm requests", async () => {
      for (let i = 0; i < WARM_REQUEST_COUNT; i += 1) {
        const warmResponse = await request("hello", undefined as never)
        assert.equal(warmResponse, "Hello from Banyan server!")
      }
    }, { iterations: WARM_REQUEST_COUNT, mode: "production-path" })
  })

  await context.test(MODULE, "non-2xx error envelope is parsed and not replayed", async () => {
    const mock = installMockFetch(async () => jsonResponse({
      ok: false,
      error: {
        code: "http_409",
        message: "Another refresh is already running for this document; retry when it finishes",
      },
    }, 409))
    try {
      resetZoteroPortForTests()
      const error = await captureError(() => request("refresh", {
        documentId: "http-test-document",
        style: { id: "http-test-style", title: "HTTP Test Style" },
        contexts: [],
        syncItems: false,
      }))

      assert.ok(isRequestError(error))
      assert.ok(error instanceof BanyanRequestError)
      assert.equal(error.kind, "http")
      assert.equal(error.code, "http_409")
      assert.equal(error.status, 409)
      // A 409 means the server answered: replaying the body on the fallback port
      // could run the same generation twice.
      assert.equal(mock.calls.length, 1)

      const message = describeRequestError(error)
      assert.ok(message.length > 0)
      assert.ok(!/无法连接|Cannot reach/.test(message), "409 must not be reported as a network error")
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
    }
  })

  await context.test(MODULE, "connection failure retries the alternate port", async () => {
    const mock = installMockFetch(async (_url, call) => {
      if (call === 1) {
        throw new TypeError("Failed to fetch #1")
      }
      return jsonResponse({ ok: true, data: "Hello from Banyan server!" })
    })
    try {
      resetZoteroPortForTests()
      const result = await request("hello", undefined as never)
      assert.equal(result, "Hello from Banyan server!")
      assert.equal(mock.calls.length, 2)
      // The retry must go to the other candidate port, not repeat the same one.
      const ports = mock.calls.map(portOf)
      assert.equal(ports[0], DEFAULT_ZOTERO_PORT)
      assert.equal(ports[1], FALLBACK_ZOTERO_PORT)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
    }
  })

  await context.test(MODULE, "both connection attempts fail and the first error is kept", async () => {
    const mock = installMockFetch(async (_url, call) => {
      throw new TypeError(`Failed to fetch #${call}`)
    })
    try {
      resetZoteroPortForTests()
      const error = await captureError(() => request("hello", undefined as never))
      assert.ok(isRequestError(error))
      assert.equal(error.kind, "offline")
      assert.equal(mock.calls.length, 2)
      // The retry's diagnostic is appended, but the first attempt stays primary.
      assert.ok(error.detail.includes("Failed to fetch #1"), `detail was: ${error.detail}`)
      assert.ok(error.detail.includes("Retry"), `detail was: ${error.detail}`)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
    }
  })

  await context.test(MODULE, "requestUnlisted uses the same transport for host-only routes", async () => {
    const mock = installMockFetch(async (url) => {
      assert.ok(url.includes("/banyan/document-items"))
      return jsonResponse({ ok: true, data: { items: [] } })
    })
    try {
      resetZoteroPortForTests()
      const result = await requestUnlisted<{ items: unknown[] }>("document-items", {
        documentId: "http-test-document",
        contexts: [],
      })
      assert.ok(result)
      assert.equal(result.items.length, 0)
    }
    finally {
      mock.restore()
      resetZoteroPortForTests()
    }
  })

  // Strategy A/B: read `response.json()` versus `text()` + `JSON.parse`.
  // Same parsed envelope; the shipped code uses `response.json()` on the success
  // path (fastest in the WPS benchmark below) and `text()` only for non-2xx
  // answers, where the raw body is kept for diagnostics.
  for (const size of [10, 50]) {
    await context.test(MODULE, `body parse strategy size=${size}`, async () => {
      const payload = makeRefreshPayload(size)
      const iterations = 100
      for (let i = 0; i < 10; i += 1) {
        await (await new Response(payload)).json()
      }

      const jsonMs = await context.measure(MODULE, "response.json()", async () => {
        for (let i = 0; i < iterations; i += 1) {
          const parsed = await (new Response(payload)).json() as { ok?: boolean }
          assert.equal(parsed.ok, true)
        }
      }, { size, iterations, mode: "json" })

      const textMs = await context.measure(MODULE, "text+JSON.parse", async () => {
        for (let i = 0; i < iterations; i += 1) {
          const text = await (new Response(payload)).text()
          const parsed = JSON.parse(text) as { ok?: boolean }
          assert.equal(parsed.ok, true)
        }
      }, { size, iterations, mode: "text+parse" })

      context.note(
        `http body parse size=${size}: response.json()=${jsonMs.toFixed(2)} ms, text+JSON.parse=${textMs.toFixed(2)} ms (${iterations} iterations); success path uses response.json(), error path uses text`,
      )
    })
  }

  // Strategy B: sequential fallback (shipped) versus racing both ports.
  // Racing is faster but would send a side-effecting refresh to both ports when
  // two Zotero instances are listening, so the consistent result wins.
  await context.test(MODULE, "port fallback strategy sequential vs parallel", async () => {
    const iterations = 20
    const attempt = async (fails: boolean, value: string): Promise<string> => {
      await delay(5)
      if (fails) {
        throw new TypeError("Failed to fetch")
      }
      return value
    }
    const sequential = () => attempt(true, "23119").catch(() => attempt(false, "23124"))
    const parallel = async (): Promise<string> => {
      const results = await Promise.allSettled([
        attempt(true, "23119"),
        attempt(false, "23124"),
      ])
      const fulfilled = results.find((result) => result.status === "fulfilled")
      if (!fulfilled || fulfilled.status !== "fulfilled") {
        throw new Error("no port answered")
      }
      return fulfilled.value
    }

    assert.equal(await sequential(), FALLBACK_ZOTERO_PORT)
    assert.equal(await parallel(), FALLBACK_ZOTERO_PORT)

    const sequentialMs = await context.measure(MODULE, "sequential fallback", async () => {
      for (let i = 0; i < iterations; i += 1) {
        await sequential()
      }
    }, { iterations, mode: "sequential" })
    const parallelMs = await context.measure(MODULE, "parallel race", async () => {
      for (let i = 0; i < iterations; i += 1) {
        await parallel()
      }
    }, { iterations, mode: "parallel" })

    context.note(
      `http port fallback ${iterations} probes: sequential=${sequentialMs.toFixed(2)} ms, parallel=${parallelMs.toFixed(2)} ms; sequential kept for side-effect safety`,
    )
  })
}
