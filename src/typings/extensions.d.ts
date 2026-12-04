/**
 * Host-side extension types for the backend contract.
 *
 * `src/typings/http.d.ts`, `item.d.ts` and `style.d.ts` are byte-for-byte
 * mirrors of the Zotero-side contract and must not be edited. Anything the WPS
 * host adds on top of that contract is declared here instead:
 *
 * - `source.decisions` / `contexts[].decisions` (host-private document item
 *   decisions the backend forwards but never shows to style scripts);
 * - non-fatal `refresh` warnings;
 * - the `document-items` routes added by the B1 document item check.
 *
 * Keep these shapes in sync with the main repository's `typings/server.d.ts`.
 */
import type { CitationContext, CitationSource } from "./style"

/** Host-private per-URI decisions persisted in `citation.source.decisions`. */
export type CitationDecisions = Record<string, string>

/** A citation source carrying the host-private decisions extension. */
export type CitationSourceWithDecisions = CitationSource & {
  decisions?: CitationDecisions
}

/** A refresh context carrying the host-private decisions extension. */
export type CitationContextWithDecisions = CitationContext & {
  decisions?: CitationDecisions
}

/** A non-fatal problem found while refreshing (mirrors `RefreshWarning`). */
export type RefreshWarning = {
  code: "inaccessible-item"
  /** Banyan citation context id whose cite could not be resolved. */
  contextId: string
  /** Zotero item URI that could not be accessed. */
  uri: string
  reason: "deleted" | "cross-library" | "unknown-group" | "invalid-uri"
}

/** `/refresh` data extension: warnings never change the HTTP status. */
export type RefreshDataWithWarnings = {
  warnings?: RefreshWarning[]
}

/* --- B1 document item routes (not in the read-only RouteTable yet) --- */

export type DocumentItemsRequestData = {
  documentId: string
  contexts: CitationContextWithDecisions[]
  /** Include entries already marked ignored so the UI can unignore them. */
  includeIgnored?: boolean
}

export type DocumentItemInfo = {
  uri: string
  reason: RefreshWarning["reason"]
  /** Cached title for display, when the context has one. */
  title?: string
  /** Cached item type for display, when the context has one. */
  itemType?: string
  /** True when the document carries a decision marking this URI ignored. */
  ignored?: boolean
}

export type DocumentItemsResponseData = {
  items: DocumentItemInfo[]
}

export type DocumentItemsImportRequestData = {
  documentId: string
  contexts: CitationContextWithDecisions[]
  /** Omit to import every cross-library item; an explicit empty array imports nothing. */
  uris?: string[]
}

export type ImportedDocumentItem = {
  oldUri: string
  newUri: string
  itemId: number
  key: string
  libraryID: number
}

export type DocumentItemsImportFailure = {
  uri: string
  message: string
}

export type DocumentItemsImportResponseData = {
  imported: ImportedDocumentItem[]
  failed: DocumentItemsImportFailure[]
}
