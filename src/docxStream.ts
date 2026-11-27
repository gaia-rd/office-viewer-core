// Streaming Word viewer (navi3 office-streaming D2): manifest, block chunks
// on demand, server-side search. The shapes follow `Navi.Office.DocxStream`
// on the server (`GET /api/office/docx/manifest`, `/docx/blocks`,
// `/docx/search`); pictures come from `/api/office/media/:id` URLs.
//
// Pure TypeScript with no dependencies, like `stream.ts`: the HTTP call is
// injected (`fetchJson`), so web (authFetch) and React Native (fetch + bearer
// header) share the cache, de-duplication and token refresh.

import type { DocxPageInfo, Run } from "./types";
import { LruCache, SharedRequest, StreamHttpError, abortError } from "./stream";
import type { FetchJson } from "./stream";

// ── Wire types ──────────────────────────────────────────────────────────────

/** A run in a streamed block: the same shape as a docx IR run. */
export type DocxStreamRun = Run;

export interface DocxStreamImage {
  r_id?: string;
  name?: string;
  width_px?: number;
  height_px?: number;
  media_id?: string;
  url?: string;
  data_url?: string | null;
  alt?: string;
}

export interface DocxStreamCell {
  text: string;
  runs?: DocxStreamRun[];
  col_span?: number;
  row_span?: number;
  v_merge?: "restart" | "continue" | null;
  background?: string | null;
}

/** One paragraph-level IR entry, as `sections[].paragraphs` of the docx IR. */
export interface DocxStreamItem {
  type: string;
  level?: number | null;
  alignment?: string;
  spacing?: { before_px: number; after_px: number; line: number };
  indent?: { left_px: number; right_px: number; first_line_px: number };
  runs?: DocxStreamRun[];
  images?: DocxStreamImage[];
  rows?: DocxStreamCell[][];
  grid_cols_px?: number[];
}

export interface DocxStreamBlock {
  index: number;
  /** "p" paragraph, "t" table, "s" section break. */
  kind: "p" | "t" | "s";
  items: DocxStreamItem[];
}

export interface DocxChunkRef {
  /** First block index, inclusive. */
  from: number;
  /** Last block index, exclusive. */
  to: number;
  /** Estimated rendered height, until the chunk is measured. */
  est_px: number;
}

export interface DocxOutlineEntry {
  block: number;
  level: number;
  text: string;
}

export interface DocxManifest {
  ok: true;
  format: "docx";
  path: string;
  object_token: string;
  writable: boolean;
  title: string;
  file_bytes: number;
  xml_bytes: number;
  block_count: number;
  chunks: DocxChunkRef[];
  outline: DocxOutlineEntry[];
  outline_truncated?: boolean;
  sections: Array<{ from: number; to: number; page: DocxPageInfo }>;
  page: DocxPageInfo;
  default_font: { family: string; size_px: number };
  counts: { paragraphs: number; tables: number; images: number };
  /** Signed capability for the blocks, search and media endpoints. */
  token: string;
  token_ttl_s: number;
  /** False when the file is over the server's whole-document viewer limit. */
  legacy_view_ok: boolean;
  max_blocks_per_request: number;
  /** "/api/office/media/{media_id}?t=..." */
  media_url_template: string;
}

export interface DocxSearchHit {
  block: number;
  snippet: string;
}

export interface DocxSearchResult {
  hits: DocxSearchHit[];
  truncated: boolean;
}

// ── Pure helpers ────────────────────────────────────────────────────────────

/**
 * Whether a docx opens streamed. Small files keep the whole-document path
 * (`GET /api/office/view`); the server says which is which.
 */
export function preferDocxStreaming(manifest: Pick<DocxManifest, "legacy_view_ok">): boolean {
  return manifest.legacy_view_ok === false;
}

/** Index of the chunk holding `block` (chunks are sorted, contiguous). -1 when outside. */
export function chunkForBlock(chunks: DocxChunkRef[], block: number): number {
  let lo = 0;
  let hi = chunks.length - 1;
  while (lo <= hi) {
    const mid = (lo + hi) >> 1;
    const c = chunks[mid];
    if (block < c.from) hi = mid - 1;
    else if (block >= c.to) lo = mid + 1;
    else return mid;
  }
  return -1;
}

/** Top offset of every chunk, plus the total height as the last element. */
export function chunkOffsets(chunks: DocxChunkRef[], measured: ReadonlyMap<number, number>): number[] {
  const out = new Array<number>(chunks.length + 1);
  let y = 0;
  for (let i = 0; i < chunks.length; i++) {
    out[i] = y;
    y += measured.get(i) ?? chunks[i].est_px;
  }
  out[chunks.length] = y;
  return out;
}

/** Chunks intersecting `[top - overscan, top + height + overscan)`, as `[start, end)`. */
export function visibleChunks(
  offsets: number[],
  top: number,
  height: number,
  overscan = 800,
): { start: number; end: number } {
  const n = offsets.length - 1;
  if (n <= 0) return { start: 0, end: 0 };
  const lo = Math.max(0, top - overscan);
  const hi = top + Math.max(height, 1) + overscan;
  // First chunk whose bottom is below `lo`.
  let a = 0;
  let b = n - 1;
  while (a < b) {
    const mid = (a + b) >> 1;
    if (offsets[mid + 1] <= lo) a = mid + 1;
    else b = mid;
  }
  let end = a;
  while (end < n && offsets[end] < hi) end++;
  return { start: a, end: Math.max(end, a + 1) };
}

export function docxMediaUrl(manifest: Pick<DocxManifest, "media_url_template">, mediaId: string): string {
  return manifest.media_url_template.replace("{media_id}", encodeURIComponent(mediaId));
}

// ── Session ─────────────────────────────────────────────────────────────────

export interface DocxSessionOptions {
  path: string;
  fetchJson: FetchJson;
  /** How many chunks' IR to keep. */
  chunkCacheSize?: number;
  onRevisionChanged?: (next: DocxManifest, prev: DocxManifest) => void;
}

function tokenExpired(res: { status: number; body: unknown }): boolean {
  return res.status === 403 && (res.body as { detail?: { reason?: string } } | null)?.detail?.reason === "token_expired";
}

/**
 * One open streamed Word file: the manifest, an LRU of chunks, de-duplicated
 * chunk requests, the token refresh and the search. No DOM.
 */
export class DocxSession {
  manifest: DocxManifest | null = null;
  readonly chunks: LruCache<number, DocxStreamBlock[]>;
  private inflight = new Map<number, SharedRequest<DocxStreamBlock[]>>();
  private readonly opts: DocxSessionOptions;

  constructor(opts: DocxSessionOptions) {
    this.opts = opts;
    this.chunks = new LruCache(opts.chunkCacheSize ?? 24);
  }

  static manifestUrl(path: string): string {
    return `/api/office/docx/manifest?path=${encodeURIComponent(path)}`;
  }

  async open(signal?: AbortSignal): Promise<DocxManifest> {
    const res = await this.opts.fetchJson(DocxSession.manifestUrl(this.opts.path), signal);
    if (res.status !== 200) throw new StreamHttpError(res.status, res.body);
    this.manifest = res.body as DocxManifest;
    return this.manifest;
  }

  mediaUrl(mediaId: string): string {
    if (!this.manifest) throw new Error("DocxSession.mediaUrl before open()");
    return docxMediaUrl(this.manifest, mediaId);
  }

  cached(chunk: number): DocxStreamBlock[] | undefined {
    return this.chunks.get(chunk);
  }

  /**
   * Blocks of chunk `i`, from the cache or one request; concurrent asks share
   * it. `signal` covers this caller only: the shared request is cancelled
   * once every caller waiting on it has aborted.
   */
  getChunk(i: number, signal?: AbortSignal): Promise<DocxStreamBlock[]> {
    if (signal?.aborted) return Promise.reject(abortError());
    const hit = this.chunks.get(i);
    if (hit) return Promise.resolve(hit);
    let req = this.inflight.get(i);
    if (!req || req.abandoned) {
      const next = new SharedRequest((s) => this.fetchChunk(i, s, true));
      const clear = () => {
        if (this.inflight.get(i) === next) this.inflight.delete(i);
      };
      next.promise.then(clear, clear);
      this.inflight.set(i, next);
      req = next;
    }
    return req.join(signal);
  }

  private async fetchChunk(i: number, signal: AbortSignal | undefined, retry: boolean): Promise<DocxStreamBlock[]> {
    const m = this.manifest;
    if (!m) throw new Error("DocxSession.getChunk before open()");
    const c = m.chunks[i];
    if (!c) return [];
    const url = `/api/office/docx/blocks?t=${encodeURIComponent(m.token)}&from=${c.from}&to=${c.to}`;
    const res = await this.opts.fetchJson(url, signal);
    if (retry && tokenExpired(res)) {
      const before = this.manifest;
      await this.refreshToken(signal);
      // Another revision: the chunk table changed under us; the caller reloads.
      if (before && this.manifest && before.object_token !== this.manifest.object_token) return [];
      return this.fetchChunk(i, signal, false);
    }
    if (res.status !== 200) throw new StreamHttpError(res.status, res.body);
    const blocks = (res.body as { blocks: DocxStreamBlock[] }).blocks;
    this.chunks.set(i, blocks);
    return blocks;
  }

  async search(q: string, signal?: AbortSignal): Promise<DocxSearchResult> {
    if (!this.manifest) throw new Error("DocxSession.search before open()");
    const url = () =>
      `/api/office/docx/search?t=${encodeURIComponent(this.manifest!.token)}&q=${encodeURIComponent(q)}`;
    let res = await this.opts.fetchJson(url(), signal);
    if (tokenExpired(res)) {
      await this.refreshToken(signal);
      res = await this.opts.fetchJson(url(), signal);
    }
    if (res.status !== 200) throw new StreamHttpError(res.status, res.body);
    const body = res.body as Partial<DocxSearchResult>;
    return { hits: body.hits ?? [], truncated: !!body.truncated };
  }

  /**
   * New token after expiry. Same object: only the token changes. Another
   * object (somebody saved): the chunk cache is dropped and
   * `onRevisionChanged` fires.
   */
  async refreshToken(signal?: AbortSignal): Promise<DocxManifest> {
    const prev = this.manifest;
    const next = await this.open(signal);
    if (prev && prev.object_token !== next.object_token) {
      this.chunks.clear();
      this.opts.onRevisionChanged?.(next, prev);
    }
    return next;
  }
}
