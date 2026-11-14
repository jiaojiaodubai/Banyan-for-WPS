/**
 * 尾注性能基准（选型用）：在临时文档里构造 5 章 × 10 个尾注引注，比较当前
 * range-scoped 收集实现与 VBA 风格的全量遍历，另外测量几个单点宿主调用的中位耗时。
 *
 * 运行（由 Lead 在真实 WPS 中执行，不要与 test/index.ts 并发，避免抢占调试桥）：
 *
 * ```shell
 * npx wps-bridge run ./test/endnote-bench.ts --expect-report --launch
 * ```
 *
 * 只做测量与对照实现内联，不修改 src/；跑完关闭临时文档，不污染用户文档。
 */
import {
  CHAPTER_BREAK_CODE_EN,
  NOTE_TYPE_ENDNOTE,
  NOTE_TYPE_FOOTNOTE,
  collectNoteCitationsInRange,
  createNoteCitationAtRange,
  duplicateRangeLike,
  fieldHasCodeKind,
  getBanyanFieldCode,
  noteTypeInDocument,
} from "../src/utils/field"
import { getChapterBreakBoundsAtPosition } from "../src/modules/chapter-break"
import { getDocumentEnd, makeNoteCitation } from "./fixtures"

const CHAPTERS = 5
const NOTES_PER_CHAPTER = 10
const TOTAL_NOTES = CHAPTERS * NOTES_PER_CHAPTER
const FOOTNOTES = 50
const LOG_FILE_NAME = "Banyan-for-WPS-endnote-bench.log"
const FIXTURE_TEXT = "Banyan performance test. "
const FIXTURE_PROPERTY = "BANYAN_TEST_FIXTURE"

type BenchMetric = {
  name: string
  totalMs: number
  attributes: string[]
  perItemCount: number
}

type BenchResult = {
  name: string
  status: "pass" | "fail"
  error?: string
}

type MeasureOptions = {
  attributes?: string[]
  perItemCount?: number
  samples?: number
}

type FixtureProperties = {
  Add: (name: string, link: boolean, type: number, value: string) => unknown
}

function describeError(error: unknown): string {
  if (error instanceof Error) return `${error.name}: ${error.message}`
  return String(error)
}

function formatMs(milliseconds: number): string {
  if (milliseconds >= 1000) return `${(milliseconds / 1000).toFixed(3)} s`
  return `${milliseconds.toFixed(2)} ms`
}

function formatMetric(metric: BenchMetric): string {
  const attributes = metric.attributes.length > 0 ? ` ${metric.attributes.join(" ")}` : ""
  const perItem = metric.perItemCount > 0
    ? ` perItem=${formatMs(metric.totalMs / metric.perItemCount)}`
    : ""
  return `[TIME] endnote.${metric.name}${attributes} total=${formatMs(metric.totalMs)}${perItem} statistic=median`
}

/** 中位数（会先复制再排序，不修改调用方数组）。 */
function median(values: number[]): number {
  const sorted = [...values].sort((left, right) => left - right)
  return sorted[Math.floor(sorted.length / 2)]
}

/** 给临时文档打标记，异常中断后 `test/index.ts` 的残留清理能认出它。 */
function markFixture(document: Wps.Document): void {
  try {
    const properties = (document as unknown as { CustomDocumentProperties?: FixtureProperties })
      .CustomDocumentProperties
    properties?.Add(FIXTURE_PROPERTY, false, 4, "1")
  }
  catch (error) {
    // 打标记失败不致命：清理时还会按“未保存 + 开头是测试文本”兜底。
    console.warn("[Banyan Bench] 临时文档标记失败：", String(error))
  }
}

/** 文档末尾追加一个原始 ChapterBreak 域（基准只看域数量与位置，不读 Data 语义）。 */
function insertChapterBreakField(): Wps.Field {
  const range = getDocumentEnd()
  const field = range.Fields.Add(
    range,
    wps.Enum.wdFieldAddin,
    ` ==========${CHAPTER_BREAK_CODE_EN} (Do not edit)========== `,
    false,
  )
  field.Data = JSON.stringify({
    type: "chapter-break",
    style: { id: "bench-style", title: "Bench Style", citationType: "note-citation" },
    bibliographyTitleStyle: "Banyan Bench Bibliography Title",
    bibliographyEntryStyle: "Banyan Bench Bibliography Entry",
    content: { text: "", marks: [] },
  })
  return field
}

/**
 * 构造 5 章 × 10 个尾注引注 + 5 个 ChapterBreak（第 K 个分隔符在第 K 章之后）。
 * 固定假数据直接建域，不请求 Banyan 后端。
 */
function buildFixture(document: Wps.Document): void {
  document.Content.Text = FIXTURE_TEXT
  for (let chapter = 1; chapter <= CHAPTERS; chapter += 1) {
    getDocumentEnd().InsertAfter(`CH-${chapter} `)
    for (let index = 1; index <= NOTES_PER_CHAPTER; index += 1) {
      const id = `bench-${chapter}-${String(index).padStart(2, "0")}`
      createNoteCitationAtRange(getDocumentEnd(), makeNoteCitation(id), NOTE_TYPE_ENDNOTE)
    }
    insertChapterBreakField()
  }
}

function collectChapterBreakFields(document: Wps.Document): Wps.Field[] {
  const fields: Wps.Field[] = []
  const contentFields = document.Content.Fields
  const count = contentFields.Count
  for (let i = 1; i <= count; i += 1) {
    const field = contentFields.Item(i)
    if (field.Type !== wps.Enum.wdFieldAddin) continue
    if (fieldHasCodeKind(field, "chapter")) fields.push(field)
  }
  return fields
}

/** 第 K 章范围 = [第 K-1 个 ChapterBreak 起点, 第 K 个 ChapterBreak 起点)。 */
function buildChapterRanges(document: Wps.Document, breaks: Wps.Field[]): Wps.Range[] {
  const content = document.Content
  const ranges: Wps.Range[] = []
  for (let index = 0; index < CHAPTERS; index += 1) {
    const start = index === 0 ? content.Start : breaks[index - 1].Code.Start - 1
    const end = breaks[index] ? breaks[index].Code.Start - 1 : content.End
    ranges.push(duplicateRangeLike(content, start, end))
  }
  return ranges
}

/** 当前实现：每个章节范围用宿主 range-scoped 集合收集，再按引用位置过滤。 */
function countRangeScoped(ranges: Wps.Range[]): number {
  let total = 0
  for (const range of ranges) {
    total += collectNoteCitationsInRange(range).length
  }
  return total
}

/**
 * 对照实现（VBA 风格，内联脚本实现，不引用 src 的收集器）：遍历全部尾注，按
 * `note.Reference.Start` 是否落在章节范围内过滤。
 */
function countVbaStyle(ranges: Wps.Range[]): number {
  const endnotes = wps.ActiveDocument.Endnotes
  // 与 VBA 一致：集合计数只读一次。
  const count = endnotes.Count
  let total = 0
  for (const range of ranges) {
    const start = range.Start
    const end = range.End
    for (let i = 1; i <= count; i += 1) {
      const note = endnotes.Item(i)
      let referenceStart = 0
      try {
        referenceStart = note.Reference.Start
      }
      catch {
        continue
      }
      if (referenceStart < start || referenceStart >= end) continue
      if (note.Range.Fields.Count === 0) continue
      const field = note.Range.Fields.Item(1)
      if (field.Type !== wps.Enum.wdFieldAddin) continue
      const parsed = getBanyanFieldCode(field)
      if (!parsed || parsed.kind !== "citation") continue
      total += 1
    }
  }
  return total
}

function writeReportToDesktop(report: string): string {
  const path = `${wps.Env.GetDesktopPath()}\\${LOG_FILE_NAME}`
  const wrote = wps.FileSystem.WriteFile(path, report)
  if (!wrote) throw new Error(`WPS FileSystem.WriteFile returned false for ${path}`)
  return path
}

export default async function runEndnoteBenchmark(): Promise<void> {
  const startedAt = performance.now()
  const originalDocument = Application.ActiveDocument
  const originalRange = originalDocument ? wps.Selection.Range.Duplicate : null
  const originalScreenUpdating = Application.ScreenUpdating
  const metrics: BenchMetric[] = []
  const results: BenchResult[] = []
  const notes: string[] = []
  let benchDocument: Wps.Document | null = null

  const restoreScreenUpdating = (): void => {
    Application.ScreenUpdating = originalScreenUpdating
  }

  /** 独立采样后取中位数，与 test/index.ts 的 measureMedian 语义一致。 */
  const measure = async (
    name: string,
    callback: () => void,
    options: MeasureOptions = {},
  ): Promise<number> => {
    const samples = options.samples ?? 3
    const values: number[] = []
    for (let i = 0; i < samples; i += 1) {
      const sampleStartedAt = performance.now()
      callback()
      values.push(performance.now() - sampleStartedAt)
    }
    const medianMs = median(values)
    metrics.push({
      name,
      totalMs: medianMs,
      attributes: options.attributes ?? [],
      perItemCount: options.perItemCount ?? 1,
    })
    return medianMs
  }

  const runItem = async (name: string, callback: () => void | Promise<void>): Promise<void> => {
    try {
      await callback()
      results.push({ name, status: "pass" })
    }
    catch (error) {
      results.push({ name, status: "fail", error: describeError(error) })
      console.error(`[Banyan Bench] endnote.${name} 失败：`, error)
    }
  }

  let chapterRanges: Wps.Range[] = []
  let currentCollectMs = 0
  let vbaCollectMs = 0
  let fixtureReady = false

  try {
    benchDocument = Application.Documents.Add()
    markFixture(benchDocument)
    benchDocument.Activate()
    const document = benchDocument

    await runItem("fixture", () => {
      // 大夹具构造时关闭重绘；测量阶段恢复原值，反映真实交互成本。
      Application.ScreenUpdating = false
      try {
        buildFixture(document)
      }
      finally {
        restoreScreenUpdating()
      }
      const breaks = collectChapterBreakFields(document)
      if (breaks.length !== CHAPTERS) {
        throw new Error(`章节分隔符数量=${breaks.length}，期望 ${CHAPTERS}`)
      }
      chapterRanges = buildChapterRanges(document, breaks)
      const collected = countRangeScoped(chapterRanges)
      if (collected !== TOTAL_NOTES) {
        throw new Error(`尾注引注数量=${collected}，期望 ${TOTAL_NOTES}`)
      }
      fixtureReady = true
      notes.push(
        `fixture: endnotes=${document.Endnotes.Count} chapterBreaks=${breaks.length} contentFields=${document.Content.Fields.Count} documentFields=${document.Fields.Count}`,
      )
    })

    if (fixtureReady && chapterRanges.length === CHAPTERS) {
      await runItem("collectNoteCitationsInRange", async () => {
        let collected = 0
        currentCollectMs = await measure("collectNoteCitationsInRange", () => {
          collected = countRangeScoped(chapterRanges)
        }, {
          attributes: [`size=${TOTAL_NOTES}`, `chapters=${CHAPTERS}`],
          perItemCount: TOTAL_NOTES,
        })
        if (collected !== TOTAL_NOTES) {
          throw new Error(`range-scoped 收集=${collected}，期望 ${TOTAL_NOTES}`)
        }
      })

      // 对照实现同样是脚本内联逻辑，仅用于选型对比，不进入 src。
      await runItem("collectNoteCitationsVbaStyle", async () => {
        let collected = 0
        vbaCollectMs = await measure("collectNoteCitationsVbaStyle", () => {
          collected = countVbaStyle(chapterRanges)
        }, {
          attributes: [`size=${TOTAL_NOTES}`, `chapters=${CHAPTERS}`, "mode=vbaStyle"],
          perItemCount: TOTAL_NOTES,
        })
        if (collected !== TOTAL_NOTES) {
          throw new Error(`vba-style 收集=${collected}，期望 ${TOTAL_NOTES}`)
        }
      })

      await runItem("rangeEndnotesCount", async () => {
        const position = chapterRanges[2].Start
        const expected = TOTAL_NOTES - 2 * NOTES_PER_CHAPTER
        let observed = -1
        await measure("rangeEndnotesCount", () => {
          const content = document.Content
          observed = duplicateRangeLike(content, position, content.End).Endnotes.Count
        }, {
          attributes: ["size=1", "iterations=20", "mode=tail"],
          perItemCount: 1,
          samples: 20,
        })
        if (observed !== expected) {
          throw new Error(`tail Endnotes.Count=${observed}，期望 ${expected}`)
        }
        notes.push(
          `rangeEndnotesCount: duplicateRangeLike(content, chapter3Start, content.End).Endnotes.Count=${observed} (期望 ${expected})`,
        )
      })

      await runItem("footnoteFixture", () => {
        Application.ScreenUpdating = false
        try {
          for (let index = 0; index < FOOTNOTES; index += 1) {
            createNoteCitationAtRange(
              getDocumentEnd(),
              makeNoteCitation(`bench-footnote-${index}`),
              NOTE_TYPE_FOOTNOTE,
            )
          }
        }
        finally {
          restoreScreenUpdating()
        }
        if (document.Footnotes.Count !== FOOTNOTES) {
          throw new Error(`脚注引注=${document.Footnotes.Count}，期望 ${FOOTNOTES}`)
        }
        notes.push(`fixture: footnotes=${document.Footnotes.Count}（noteTypeInDocument 用例）`)
      })

      await runItem("noteTypeInDocument", async () => {
        let kind = ""
        await measure("noteTypeInDocument", () => {
          kind = noteTypeInDocument()
        }, {
          attributes: ["size=1", "iterations=3", "mode=mixedNotes"],
          perItemCount: 1,
        })
        if (kind !== NOTE_TYPE_ENDNOTE) {
          throw new Error(`noteTypeInDocument=${kind}，期望 ${NOTE_TYPE_ENDNOTE}`)
        }
      })

      await runItem("getChapterBreakBoundsAtPosition", async () => {
        const position = Math.floor((chapterRanges[2].Start + chapterRanges[2].End) / 2)
        let found = false
        await measure("getChapterBreakBoundsAtPosition", () => {
          found = getChapterBreakBoundsAtPosition(position).found
        }, {
          attributes: ["size=1", "iterations=3", "mode=chapterBreaks5"],
          perItemCount: 1,
        })
        if (!found) throw new Error("未找到章节分隔符边界")
      })
    }
  }
  catch (error) {
    results.push({ name: "runner", status: "fail", error: describeError(error) })
    console.error("[Banyan Bench] 基准运行失败：", error)
  }
  finally {
    restoreScreenUpdating()
    if (benchDocument) {
      try {
        benchDocument.Close(wps.Enum.wdDoNotSaveChanges)
      }
      catch (error) {
        results.push({ name: "closeDocument", status: "fail", error: describeError(error) })
      }
    }
    try {
      originalDocument?.Activate()
      originalRange?.Select()
    }
    catch (error) {
      results.push({ name: "restoreDocument", status: "fail", error: describeError(error) })
    }
  }

  if (currentCollectMs > 0 && vbaCollectMs > 0) {
    const ratio = currentCollectMs / vbaCollectMs
    const currentFaster = currentCollectMs <= vbaCollectMs
    const speedup = currentFaster ? vbaCollectMs / currentCollectMs : currentCollectMs / vbaCollectMs
    notes.push(
      `collectNoteCitationsInRange vs vba-style: current=${formatMs(currentCollectMs)} vbaStyle=${formatMs(vbaCollectMs)} ratio=${ratio.toFixed(2)}x conclusion=${currentFaster ? "range-scoped" : "vba-style"} faster by ${speedup.toFixed(2)}x`,
    )
  }

  const passed = results.filter((result) => result.status === "pass").length
  const failed = results.length - passed
  const report = [
    "Banyan for WPS endnote performance benchmark",
    "========================================================================",
    `[INFO] generatedAt=${new Date().toISOString()}`,
    `[INFO] WPS=${Application.Version}; userAgent=${navigator.userAgent}`,
    "[INFO] scope=endnote citation collection/scope helpers; fixed fixture data, no Banyan backend",
    `[INFO] fixture=${CHAPTERS} chapters x ${NOTES_PER_CHAPTER} endnote citations (size=${TOTAL_NOTES}); chapterBreaks=${CHAPTERS}; footnotes=${FOOTNOTES} for noteTypeInDocument`,
    "[INFO] statistic=median; samples=3 (rangeEndnotesCount samples=20)",
    "",
    "[TESTS]",
    ...results.map((result) =>
      `[${result.status === "pass" ? "PASS" : "FAIL"}] endnote.${result.name}${result.error ? ` error=${result.error}` : ""}`,
    ),
    "",
    "[PERFORMANCE]",
    ...metrics.map(formatMetric),
  ]
  if (notes.length > 0) {
    report.push("", "[NOTES]", ...notes.map((note) => `[INFO] ${note}`))
  }
  report.push(
    "",
    "[SUMMARY]",
    `tests=${results.length} passed=${passed} failed=${failed} metrics=${metrics.length} total=${formatMs(performance.now() - startedAt)}`,
    "",
  )

  const output = report.join("\n")
  let logPath: string | null = null
  try {
    logPath = writeReportToDesktop(output)
  }
  catch (error) {
    console.error("[Banyan Bench] Failed to write benchmark report.", error)
  }
  console.info(output)
  console.info(
    logPath
      ? `[Banyan Bench] 报告已写入 ${logPath}`
      : "[Banyan Bench] 报告写入桌面失败，详见上方错误。",
  )
}
