import type { HttpPath, ResponsePayload, RouteTable } from "../typings/http"
import { useI10n } from "./i10n"
import { logError, logWarn } from "./log"

export const DEFAULT_ZOTERO_PORT = "23119"
export const FALLBACK_ZOTERO_PORT = "23124"
const ZOTERO_API_HOST = "127.0.0.1"

const HTTP_MESSAGE_ZH = {
  offline:
    "无法连接到 Zotero 本地服务器，请启动 Zotero 客户端并确保 Banyan 插件已启用后重试。",
  busy: "上一次刷新尚未结束，请稍候重试。",
  rateLimit: "请求过于频繁，请稍候重试。",
  invalidParams: "请求参数无效，请检查文档与样式状态后重试。",
  styleMissing: "样式生成失败，请检查样式脚本或重新安装内置样式。",
  internal: "Zotero 报告内部错误，请查看 Zotero 调试日志后重试。",
  timeout: "等待 Zotero 响应超时，请稍候重试。",
  protocol: "无法解析 Zotero 返回的数据。",
  generic: "操作未完成，请重试；若持续失败，请查看 Zotero 调试日志。",
}
const HTTP_MESSAGE_EN = {
  offline:
    "Cannot reach the local Zotero server. Start Zotero, make sure the Banyan plugin is enabled, then retry.",
  busy: "Another refresh is still running. Wait a moment and retry.",
  rateLimit: "Too many requests. Wait a moment and retry.",
  invalidParams: "The request was rejected. Check the document/style state, then retry.",
  styleMissing:
    "The style failed to generate. Check the style script or reinstall the built-in style.",
  internal: "Zotero reported an internal error. Check the Zotero debug log, then retry.",
  timeout: "Zotero did not answer in time. Wait a moment and retry.",
  protocol: "Cannot parse the data returned by Zotero.",
  generic:
    "The operation did not complete. Retry; if it happens again, check the Zotero debug log.",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { http: HTTP_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { http: HTTP_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { http: HTTP_MESSAGE_EN },
})

/**
 * How a request failed. Callers use this to choose between "Zotero is not
 * running", "the server answered and rejected us" and "the answer was broken".
 */
export type RequestErrorKind =
  /** No server answered on any candidate port (connection class). */
  | "offline"
  /** The request timed out; retrying would consume another full budget. */
  | "timeout"
  /** The server answered with a non-2xx status or an error envelope. */
  | "http"
  /** The server answered 2xx but the payload is not a Banyan envelope. */
  | "protocol"

/**
 * A failed Banyan request.
 *
 * `code` is the backend error code when one is available (`http_409`,
 * `invalid_params`, ...); `status` is the HTTP status when the server answered.
 * `detail` keeps the raw response body / transport text for logs only.
 */
export class BanyanRequestError extends Error {
  readonly kind: RequestErrorKind
  readonly code: string
  readonly status: number
  readonly detail: string

  constructor(
    kind: RequestErrorKind,
    code: string,
    message: string,
    options: { status?: number, detail?: string } = {},
  ) {
    super(message)
    this.name = "BanyanRequestError"
    this.kind = kind
    this.code = code
    this.status = options.status ?? 0
    this.detail = options.detail ?? ""
  }
}

/** True for errors thrown by `request`/`requestUnlisted`. */
export function isRequestError(error: unknown): error is BanyanRequestError {
  return error instanceof BanyanRequestError
}

/**
 * User-facing message for a failed request.
 *
 * Known codes are localized on purpose: `http_409` means "another refresh is
 * still running", not a generic network failure, and the backend message is not
 * guaranteed to be in the user's language. Unknown codes fall back to the
 * server message when present.
 */
export function describeRequestError(error: unknown): string {
  if (!isRequestError(error)) {
    return t("http.generic")
  }
  switch (error.kind) {
    case "offline":
      return t("http.offline")
    case "timeout":
      return t("http.timeout")
    case "protocol":
      return t("http.protocol")
    case "http":
      break
  }

  switch (error.code) {
    case "http_409":
      return t("http.busy")
    case "http_429":
      return t("http.rateLimit")
    case "invalid_params":
    case "http_400":
      return t("http.invalidParams")
    case "style_not_found":
      return t("http.styleMissing")
    case "internal_error":
    case "http_500":
      return t("http.internal")
    default:
      // The server answered with something we do not know how to phrase:
      // prefer its own message when it is non-empty.
      return error.message.length > 0 ? error.message : t("http.generic")
  }
}

/**
 * One retry attempt's diagnostic text. Both the first and the retry attempt are
 * kept so a failure after a port switch never hides the original problem.
 */
function appendAttemptDetail(
  first: BanyanRequestError,
  retryPort: string,
  retryError: BanyanRequestError,
): BanyanRequestError {
  const detail = [
    `First attempt: ${first.detail || first.message}`,
    `Retry (port ${retryPort}): ${retryError.detail || retryError.message}`,
  ].join("\n")
  // Re-key the first error so its kind/code/message (the user-facing part) stays
  // the primary diagnosis; only the log detail grows.
  return new BanyanRequestError(first.kind, first.code, first.message, {
    status: first.status,
    detail,
  })
}

let activeZoteroPort = DEFAULT_ZOTERO_PORT

/** Reset the remembered port. Only for tests that mock `fetch`. */
export function resetZoteroPortForTests(): void {
  activeZoteroPort = DEFAULT_ZOTERO_PORT
}

function getCandidatePorts(): string[] {
  const alternate = activeZoteroPort === DEFAULT_ZOTERO_PORT
    ? FALLBACK_ZOTERO_PORT
    : DEFAULT_ZOTERO_PORT
  return [activeZoteroPort, alternate]
}

export function getZoteroApiBaseUrl(): string {
  return `http://${ZOTERO_API_HOST}:${activeZoteroPort}/api/`
}

export function getBanyanApiBaseUrl(): string {
  return `http://${ZOTERO_API_HOST}:${activeZoteroPort}/banyan`
}

export function getDocumentId(): string {
  const doc = Application.ActiveDocument
  if (!doc) {
    return "__no_document__"
  }
  return doc.FullName || doc.Name || "__unnamed__"
}

/**
 * Call a Banyan route declared in the read-only `RouteTable`.
 *
 * Throws a {@link BanyanRequestError} on failure instead of alerting: one user
 * action can issue several requests (refresh loops over chapters), and the
 * entries shown to the user are aggregated by the action owner. Returns `null`
 * when the user cancelled a backend dialog.
 */
export async function request<T extends HttpPath>(
  path: T,
  data: RouteTable[T]["req"],
): Promise<RouteTable[T]["res"] | null> {
  return sendRequest<RouteTable[T]["res"]>(path, data)
}

/**
 * Call a host route that is not part of the installed backend contract yet
 * (the B1 `document-items` routes). The transport, error handling and port
 * fallback are identical to {@link request}; only the static typing is relaxed
 * so the WPS client can ship the capability before the contract copy is
 * bumped.
 */
export async function requestUnlisted<TResponse>(
  path: string,
  data: unknown,
): Promise<TResponse | null> {
  return sendRequest<TResponse>(path, data)
}

async function sendRequest<TResponse>(
  path: string,
  data: unknown,
): Promise<TResponse | null> {
  let firstConnectionError: BanyanRequestError | null = null

  for (const port of getCandidatePorts()) {
    try {
      const result = await requestAtPort<TResponse>(port, path, data)
      activeZoteroPort = port
      return result
    }
    catch (error) {
      const requestError = classifyRequestError(error)
      if (requestError.kind !== "offline") {
        // HTTP answers and malformed payloads are final: replaying a refresh on
        // another port could run the same generation twice. Only connection
        // failures (the server provably did not answer) may try the fallback.
        logError("HTTP", `Request failed for path: ${path}.`, requestError.detail || requestError)
        throw requestError
      }
      if (firstConnectionError === null) {
        firstConnectionError = requestError
        logWarn("HTTP", `Connection failed for path: ${path} on port ${port}; trying fallback.`)
      }
      else {
        // Both ports failed: keep the first attempt as the primary error and
        // append the retry so the log tells the whole story.
        firstConnectionError = appendAttemptDetail(firstConnectionError, port, requestError)
      }
    }
  }

  const finalError = firstConnectionError ?? new BanyanRequestError(
    "offline",
    "offline",
    t("http.offline"),
  )
  logError("HTTP", `Request failed for path: ${path}.`, finalError.detail || finalError)
  throw finalError
}

function classifyRequestError(error: unknown): BanyanRequestError {
  if (isRequestError(error)) {
    return error
  }
  if (error instanceof DOMException && error.name === "AbortError") {
    return new BanyanRequestError("timeout", "timeout", t("http.timeout"), {
      detail: error.message,
    })
  }
  // `fetch` rejects with a TypeError for network-layer failures (connection
  // refused, DNS, connection reset). Everything else is unexpected and must not
  // be retried on the fallback port.
  if (error instanceof TypeError) {
    return new BanyanRequestError("offline", "offline", t("http.offline"), {
      detail: error.message,
    })
  }
  const message = error instanceof Error ? error.message : String(error)
  return new BanyanRequestError("protocol", "protocol", t("http.protocol"), { detail: message })
}

async function requestAtPort<TResponse>(
  port: string,
  path: string,
  data: unknown,
): Promise<TResponse | null> {
  const url = `http://${ZOTERO_API_HOST}:${port}/banyan/${path}`
  const requestInit: RequestInit = {
    method: "POST",
    headers: {
      "Content-Type": "application/json",
      "Zotero-Allowed-Request": "1",
      "X-Banyan-Client": "Banyan for WPS",
    },
  }
  if (data !== undefined) {
    requestInit.body = JSON.stringify(data)
  }

  const response = await fetch(url, requestInit)

  if (!response.ok) {
    // Error answers are the only place the raw body is useful (the backend error
    // envelope lives there, and malformed answers should be logged verbatim).
    // Reading text here costs nothing on the success path.
    const bodyText = await response.text()
    const payload = parseEnvelope(bodyText)
    const errorPayload = payload && payload.ok === false ? payload.error : null
    const code = errorPayload && typeof errorPayload.code === "string"
      ? errorPayload.code
      : `http_${response.status}`
    const message = errorPayload && typeof errorPayload.message === "string"
      ? errorPayload.message
      : response.statusText
    throw new BanyanRequestError("http", code, message, {
      status: response.status,
      detail: truncateBody(bodyText),
    })
  }

  // Success path: `response.json()` is the fastest envelope reader in WPS
  // (benchmark in test/http.test.ts: ~0.49 ms vs ~0.62 ms per 50-context
  // response), and a successful answer never needs the raw body.
  let payload: ResponsePayload | null = null
  try {
    const parsed = await response.json() as unknown
    if (parsed && typeof parsed === "object" && !Array.isArray(parsed)) {
      payload = parsed as ResponsePayload
    }
  }
  catch (error) {
    throw new BanyanRequestError(
      "protocol",
      "protocol",
      t("http.protocol"),
      { status: response.status, detail: error instanceof Error ? error.message : String(error) },
    )
  }

  if (!payload || typeof payload.ok !== "boolean") {
    throw new BanyanRequestError(
      "protocol",
      "protocol",
      t("http.protocol"),
      { status: response.status, detail: "Envelope is not a Banyan response." },
    )
  }

  if (payload.ok === true) {
    return payload.data as TResponse
  }
  if (typeof payload.error?.code !== "string") {
    throw new BanyanRequestError(
      "protocol",
      "protocol",
      t("http.protocol"),
      { status: response.status, detail: "Envelope has no error code." },
    )
  }
  if (payload.error.code === "cancelled") {
    return null
  }
  throw new BanyanRequestError("http", payload.error.code, String(payload.error.message ?? ""), {
    status: response.status,
  })
}

function parseEnvelope(bodyText: string): ResponsePayload | null {
  if (bodyText.length === 0) {
    return null
  }
  try {
    const parsed = JSON.parse(bodyText) as unknown
    if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
      return null
    }
    return parsed as ResponsePayload
  }
  catch {
    return null
  }
}

function truncateBody(bodyText: string): string {
  return bodyText.length > 500 ? `${bodyText.slice(0, 500)}…` : bodyText
}
