/**
 * Operation lock semantics.
 *
 * The old lock dropped a second action silently. These tests pin the new bounded
 * FIFO behavior: queued actions run in order and complete, a waiter that exceeds
 * its budget fails with one readable error, the queue is not wedged afterwards,
 * and unrelated documents do not block each other.
 */
import {
  OPERATION_TIMEOUT_MS,
  OperationTimeoutError,
  isOperationPending,
  withOperationLock,
} from "../src/utils/operation-lock"
import { assert, type TestContext } from "./framework"

const MODULE = "operation-lock"
const DOC = "operation-lock-test-document"

function delay(milliseconds: number): Promise<void> {
  return new Promise((resolve) => setTimeout(resolve, milliseconds))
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

export async function runOperationLockTests(context: TestContext): Promise<void> {
  await context.test(MODULE, "queued actions run in order and all complete", async () => {
    const order: string[] = []
    const first = withOperationLock(async () => {
      order.push("a-start")
      await delay(20)
      order.push("a-end")
    }, DOC, "a")
    const second = withOperationLock(async () => {
      order.push("b")
    }, DOC, "b")
    const third = withOperationLock(async () => {
      order.push("c")
    }, DOC, "c")

    await Promise.all([first, second, third])
    assert.deepEqual(order, ["a-start", "a-end", "b", "c"])
    assert.equal(isOperationPending(DOC), false)
  })

  await context.test(MODULE, "a waiter over budget fails once and never runs", async () => {
    const blocker = withOperationLock(() => delay(80), DOC, "blocker")
    let ranDespiteTimeout = false
    const error = await captureError(() => withOperationLock(async () => {
      ranDespiteTimeout = true
    }, DOC, "queued", { timeoutMs: 10 }))

    assert.ok(error instanceof OperationTimeoutError)
    assert.ok(error.message.length > 0)
    await blocker
    assert.equal(ranDespiteTimeout, false)

    // The timed-out waiter must not leave the lock wedged.
    const value = await withOperationLock(async () => "ok", DOC, "after")
    assert.equal(value, "ok")
    assert.equal(isOperationPending(DOC), false)
  })

  await context.test(MODULE, "default budget outlasts the backend bounded lock wait", () => {
    // The backend waits up to 10 s for a document/style lock before answering
    // 409. The client queue must outlive that window so a queued refresh or
    // bibliography insert normally gets its turn and succeeds.
    assert.ok(OPERATION_TIMEOUT_MS > 10_000)
  })

  await context.test(MODULE, "different documents do not block each other", async () => {
    let releaseHolding!: () => void
    const holdingGate = new Promise<void>((resolve) => {
      releaseHolding = resolve
    })
    const holding = withOperationLock(async () => {
      await holdingGate
    }, "operation-lock-doc-a", "hold")
    const fast = await withOperationLock(async () => "fast", "operation-lock-doc-b", "fast")
    assert.equal(fast, "fast")
    releaseHolding()
    await holding
  })

  // Queue overhead diagnostic: the FIFO handoff is a promise per action; it must
  // stay far below the host work a refresh already does.
  await context.test(MODULE, "queue dispatch overhead", async () => {
    const count = 100
    const direct = await context.measure(MODULE, "direct async dispatch", async () => {
      for (let i = 0; i < count; i += 1) {
        await Promise.resolve()
      }
    }, { iterations: count, mode: "direct" })

    const queued = await context.measure(MODULE, "locked dispatch", async () => {
      for (let i = 0; i < count; i += 1) {
        await withOperationLock(async () => Promise.resolve(), DOC, "bench")
      }
    }, { iterations: count, mode: "locked" })

    context.note(`operation-lock dispatch: direct=${direct.toFixed(2)} ms locked=${queued.toFixed(2)} ms for ${count} actions`)
  })
}
