import { getBanyanApiBaseUrl, getZoteroApiBaseUrl, request } from "../src/utils/http"
import { assert, type TestContext } from "./framework"
import { getBackendStatus } from "./backend"

const MODULE = "http"
const WARM_REQUEST_COUNT = 4

export async function runHttpTests(context: TestContext): Promise<void> {
  await context.test(MODULE, "API base URLs", () => {
    assert.ok(getZoteroApiBaseUrl().endsWith("/api/"))
    assert.ok(getBanyanApiBaseUrl().endsWith("/banyan"))
  })

  // 依赖 Banyan 后端（Zotero 23119 / 调试 23124）。后端缺失时 request() 会弹alert，
  // 因此先用 test/backend.ts 的探测结果跳过，并在报告里留下提示。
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
}
