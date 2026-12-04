import type { CitationSource } from "../typings/style"
import type { CitationDecisions, CitationSourceWithDecisions } from "../typings/extensions"

/**
 * Host-private document item decisions.
 *
 * Decisions live in `citation.source.decisions` in the document and are copied
 * to the top level of each `/refresh` context. The backend strips them before a
 * style script sees the contexts and re-attaches them to the response, so they
 * survive a regeneration without becoming part of the public style contract.
 *
 * The WPS host owns the values: when a response replaces `source` (for example
 * `/citation` returns a freshly resolved source) the previous decisions must be
 * merged back in, otherwise ignoring/importing an item would be forgotten by the
 * next citation edit.
 */

/** Read and validate the decisions extension of a citation source. */
export function getSourceDecisions(source: unknown): CitationDecisions | undefined {
  if (!source || typeof source !== "object" || Array.isArray(source)) {
    return undefined
  }
  const raw = (source as { decisions?: unknown }).decisions
  if (!raw || typeof raw !== "object" || Array.isArray(raw)) {
    return undefined
  }

  const decisions: CitationDecisions = {}
  for (const [uri, decision] of Object.entries(raw)) {
    // Only non-empty string values are meaningful (the backend applies the same
    // filter); anything else is dropped instead of failing the whole source.
    if (typeof decision === "string" && decision.length > 0) {
      decisions[uri] = decision
    }
  }
  return Object.keys(decisions).length > 0 ? decisions : undefined
}

/**
 * Merge the decisions of the previous source into a replacement source.
 *
 * Response decisions win over stored ones (the backend echoes exactly what the
 * request carried); stored decisions are kept when the response omits them, so
 * an older backend or a `/citation` response cannot silently drop them.
 */
export function withPreservedDecisions(
  next: CitationSource,
  previous: CitationSource | null | undefined,
): CitationSourceWithDecisions {
  const previousDecisions = getSourceDecisions(previous)
  if (!previousDecisions) {
    return next
  }

  const nextDecisions = getSourceDecisions(next)
  const decisions: CitationDecisions = { ...previousDecisions, ...nextDecisions }
  if (Object.keys(decisions).length === 0) {
    return next
  }
  return { ...next, decisions }
}

/** Preserve decisions when a citation object is replaced by a backend response. */
export function withPreservedSourceDecisions<T extends { source: CitationSource }>(
  next: T,
  previous: T | null | undefined,
): T {
  if (!previous) {
    return next
  }
  const source = withPreservedDecisions(next.source, previous.source)
  return source === next.source ? next : { ...next, source }
}

/**
 * Apply one decision to a source and return a new source.
 *
 * `decision === null` removes the entry (and the extension itself once empty),
 * which is what "unignore" needs. This is the write primitive the B1 document
 * item UI will use on every citation field; it is pure so it can be tested
 * without a document.
 */
export function setSourceDecision(
  source: CitationSource,
  uri: string,
  decision: string | null,
): CitationSourceWithDecisions {
  const decisions: CitationDecisions = { ...(getSourceDecisions(source) ?? {}) }
  if (decision === null || decision.length === 0) {
    delete decisions[uri]
  }
  else {
    decisions[uri] = decision
  }
  if (Object.keys(decisions).length === 0) {
    const next: CitationSourceWithDecisions = { ...source }
    delete next.decisions
    return next
  }
  return { ...source, decisions }
}
