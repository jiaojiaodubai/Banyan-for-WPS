/**
 * 测试用后端探测。
 *
 * 完整测试套件里的 `http.backend hello endpoint` 会真实请求 Banyan 后端；
 * 后端不在线时 `request()` 会弹出宿主模态提示，整个页面会被阻塞。
 * 因此套件启动前先用原始 fetch 探测（不经过会弹窗的 request），把结果告诉
 * 调用方；缺失时跳过该用例并给出明确提示。
 *
 * 后端来源：Zotero HTTP Server 默认端口 23119，开发调试端口 23124（见
 * docs/DEVELOPMENT.md）。测试代码不读取任何私有配置。
 */

export type BackendStatus = {
  available: boolean
  baseUrl: string
}

const CANDIDATE_BASE_URLS = [
  "http://127.0.0.1:23119/banyan",
  "http://127.0.0.1:23124/banyan",
]

let cached: BackendStatus | null = null

async function probe(url: string): Promise<boolean> {
  try {
    const controller = new AbortController()
    const timer = setTimeout(() => controller.abort(), 1500)
    try {
      const response = await fetch(`${url}/hello`, {
        method: "POST",
        headers: {
          "Content-Type": "application/json",
          "Zotero-Allowed-Request": "1",
          "X-Banyan-Client": "Banyan for WPS",
        },
        body: "{}",
        signal: controller.signal,
      })
      if (!response.ok) return false
      const payload = await response.json() as { ok?: boolean }
      return payload?.ok === true
    }
    finally {
      clearTimeout(timer)
    }
  }
  catch {
    return false
  }
}

export async function probeBackend(): Promise<BackendStatus> {
  if (cached) return cached
  for (const baseUrl of CANDIDATE_BASE_URLS) {
    if (await probe(baseUrl)) {
      cached = { available: true, baseUrl }
      return cached
    }
  }
  cached = { available: false, baseUrl: CANDIDATE_BASE_URLS[1] }
  return cached
}

export function setBackendStatus(status: BackendStatus): void {
  cached = status
}

export function getBackendStatus(): BackendStatus {
  return cached ?? { available: false, baseUrl: CANDIDATE_BASE_URLS[1] }
}
