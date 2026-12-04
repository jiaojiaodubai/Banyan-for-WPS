import { getDocumentId } from "./http"
import { useI10n } from "./i10n"

/**
 * Serialize user actions that touch the same document.
 *
 * The old implementation dropped the second action silently ("busy"), which
 * lost clicks: a refresh that is still finishing would swallow a click on
 * "insert bibliography" and the user would see nothing happen. Actions now wait
 * in a bounded FIFO queue instead:
 *
 * - waiting is capped at {@link OPERATION_TIMEOUT_MS}, which is deliberately
 *   larger than the backend's 10 s bounded lock wait, so a queued refresh or
 *   bibliography insert normally gets its turn and completes;
 * - only when the wait exceeds the budget does the action fail with a single
 *   readable message instead of queueing behind a wedged generation forever.
 *
 * The queue is per document and lives in one page realm. The Ribbon page and the
 * settings dialog are different pages, so cross-window overlap is arbitrated by
 * the backend's bounded lock (it answers `http_409` after ≤10 s); the dialog
 * surfaces that as a readable "another refresh is still running" message.
 */

export const OPERATION_TIMEOUT_MS = 30_000

const OPERATION_MESSAGE_ZH = {
  timeout: "操作仍在进行中，请稍候重试。",
}
const OPERATION_MESSAGE_EN = {
  timeout: "Another operation is still running. Please try again in a moment.",
}

const t = useI10n({
  [wps.Enum.msoLanguageIDSimplifiedChinese]: { operation: OPERATION_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDChineseSingapore]: { operation: OPERATION_MESSAGE_ZH },
  [wps.Enum.msoLanguageIDEnglishUS]: { operation: OPERATION_MESSAGE_EN },
})

/** Thrown when an action waited for the lock longer than its budget. */
export class OperationTimeoutError extends Error {
  readonly operationName: string

  constructor(operationName: string, message: string = t("operation.timeout")) {
    super(message)
    this.name = "OperationTimeoutError"
    this.operationName = operationName
  }
}

type Waiter = {
  resolve: () => void
  timer: ReturnType<typeof setTimeout>
}

type LockState = {
  running: boolean
  waiters: Waiter[]
}

const operationLocks = new Map<string, LockState>()

function getLockState(key: string): LockState {
  const existing = operationLocks.get(key)
  if (existing) {
    return existing
  }
  const created: LockState = { running: false, waiters: [] }
  operationLocks.set(key, created)
  return created
}

function removeWaiter(state: LockState, waiter: Waiter): void {
  const index = state.waiters.indexOf(waiter)
  if (index >= 0) {
    state.waiters.splice(index, 1)
  }
}

function acquire(key: string, timeoutMs: number, operationName: string): Promise<void> {
  const state = getLockState(key)
  if (!state.running && state.waiters.length === 0) {
    state.running = true
    return Promise.resolve()
  }

  return new Promise<void>((resolve, reject) => {
    const waiter: Waiter = {
      resolve: () => {
        resolve()
      },
      timer: setTimeout(() => {
        removeWaiter(state, waiter)
        reject(new OperationTimeoutError(operationName))
      }, Math.max(0, timeoutMs)),
    }
    state.waiters.push(waiter)
  })
}

function release(key: string): void {
  const state = getLockState(key)
  const next = state.waiters.shift()
  if (next) {
    // The lock stays "running": ownership is handed directly to the next waiter.
    clearTimeout(next.timer)
    next.resolve()
    return
  }
  state.running = false
  if (state.waiters.length === 0) {
    operationLocks.delete(key)
  }
}

export function isOperationPending(docId?: string): boolean {
  const key = docId ?? getDocumentId()
  const state = operationLocks.get(key)
  return state !== undefined && (state.running || state.waiters.length > 0)
}

/**
 * Run `fn` after the previous action for the same document has finished.
 *
 * @param options.timeoutMs - how long to wait for the previous action before
 *   failing with {@link OperationTimeoutError}; defaults to
 *   {@link OPERATION_TIMEOUT_MS}.
 */
export async function withOperationLock<T>(
  fn: () => Promise<T>,
  docId?: string,
  operationName: string = "operation",
  options: { timeoutMs?: number } = {},
): Promise<T> {
  const key = docId ?? getDocumentId()
  await acquire(key, options.timeoutMs ?? OPERATION_TIMEOUT_MS, operationName)
  try {
    return await fn()
  }
  finally {
    release(key)
  }
}
