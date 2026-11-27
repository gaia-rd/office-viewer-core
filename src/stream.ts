// Streaming PPTX viewer (navi3 office-streaming, Phase 1).
//
// Additive only: nothing in types.ts changes, so a consumer at the previous
// pin keeps compiling and keeps using `GET /api/office/view`. A consumer that
// adopts this module calls `GET /api/office/pptx/manifest`, then
// `GET /api/office/pptx/slides` for the slides it shows, and loads pictures,
// fonts and video from `/api/office/media/:id` URLs instead of base64.
//
// Pure TypeScript with no dependencies: the HTTP call is injected
// (`fetchJson`), so web (authFetch) and React Native (fetch + bearer header)
// share the cache, batching and token-refresh logic.

import type { PptxIR, PptxImage, PptxSlide } from "./types";

// ── Wire types ──────────────────────────────────────────────────────────────

export interface MediaInfo {
  bytes: number;
  mime: string;
  /** "stored" entries support HTTP Range (206); "deflate" ones are served whole. */
  method: "stored" | "deflate";
}

export interface PptxManifestSlide {
  /** 1-based position in the deck. */
  index: number;
  slide_id: number;
  part: string;
  /** CRC32 of the slide XML part (hex): changes when the slide changes. */
  crc: string | null;
  xml_bytes: number | null;
  layout: string | null;
  /** media_ids the slide references directly (layout/master media are on those). */
  media: string[];
  has_notes: boolean;
  /** Filled in by the client once the slide is loaded; null in the manifest. */
  title: string | null;
}

export interface PptxManifestLayout {
  id: string;
  part: string;
  master: string | null;
  media: string[];
}

export interface PptxManifestMaster {
  id: string;
  part: string;
  media: string[];
}

export interface PptxManifest {
  ok: true;
  format: "pptx";
  version: number;
  /** Size of the stored .pptx in bytes. */
  file_bytes: number;
  /** False when the deck is over the server's whole-deck viewer limit. */
  legacy_view_ok: boolean;
  path: string;
  /** "<revision>:<hash16>" of the stored object the manifest describes. */
  object_token: string;
  writable: boolean;
  title: string | null;
  slide_size: { width_px: number; height_px: number; width_emu: number; height_emu: number };
  theme: { colors: Record<string, string>; font: string };
  fonts: Array<{ name: string; media_id: string }>;
  layouts: PptxManifestLayout[];
  masters: PptxManifestMaster[];
  slides: PptxManifestSlide[];
  media: Record<string, MediaInfo>;
  /** media_id of docProps/thumbnail.jpeg, when the file carries one. */
  thumbnail: string | null;
  /** Signed capability for the slides and media endpoints, bound to the user. */
  token: string;
  token_ttl_s: number;
  /** "/api/office/media/{media_id}?t=..." */
  media_url_template: string;
}

/** An image in a streamed slide: referenced by id, never inlined. */
export interface PptxStreamImage {
  format: string;
  width_px: number;
  height_px: number;
  media_id: string;
  url: string;
}

export interface PptxStreamSlide {
  /** Same shape as one entry of `PptxIR.slides` from /api/office/view. */
  slide: PptxSlide & { slide_id?: number | null };
  /** Keys are the same composite "{index}.{rid}" keys PptxIR.images uses. */
  images: Record<string, PptxStreamImage>;
}

export interface PptxSlidesResponse {
  ok: true;
  slides: PptxStreamSlide[];
}

export function mediaUrl(manifest: Pick<PptxManifest, "media_url_template">, mediaId: string): string {
  return manifest.media_url_template.replace("{media_id}", encodeURIComponent(mediaId));
}

// ── LRU ─────────────────────────────────────────────────────────────────────

/**
 * Least-recently-used map bounded by a total weight (count by default). Used
 * for slide IR (count) and for GPU textures (bytes), so a 300-slide deck read
 * front to back holds only the window the user is looking at.
 */
export class LruCache<K, V> {
  private map = new Map<K, { value: V; weight: number }>();
  private total = 0;
  private readonly maxWeight: number;
  private readonly weigh: (value: V) => number;
  private readonly onEvict?: (key: K, value: V) => void;

  constructor(maxWeight: number, weigh: (value: V) => number = () => 1, onEvict?: (key: K, value: V) => void) {
    this.maxWeight = maxWeight;
    this.weigh = weigh;
    this.onEvict = onEvict;
  }

  get size(): number {
    return this.map.size;
  }

  get weight(): number {
    return this.total;
  }

  has(key: K): boolean {
    return this.map.has(key);
  }

  get(key: K): V | undefined {
    const hit = this.map.get(key);
    if (!hit) return undefined;
    this.map.delete(key);
    this.map.set(key, hit);
    return hit.value;
  }

  set(key: K, value: V): void {
    const prev = this.map.get(key);
    if (prev) {
      this.total -= prev.weight;
      this.map.delete(key);
    }
    const weight = this.weigh(value);
    this.map.set(key, { value, weight });
    this.total += weight;
    this.evict(key);
  }

  delete(key: K): boolean {
    const hit = this.map.get(key);
    if (!hit) return false;
    this.map.delete(key);
    this.total -= hit.weight;
    this.onEvict?.(key, hit.value);
    return true;
  }

  clear(): void {
    for (const [k, v] of this.map) this.onEvict?.(k, v.value);
    this.map.clear();
    this.total = 0;
  }

  keys(): K[] {
    return [...this.map.keys()];
  }

  // The entry just inserted is never evicted by its own insertion, even when
  // it alone outweighs the budget: dropping what the caller is about to use
  // would make it fetch forever.
  private evict(keep: K): void {
    for (const [k, v] of this.map) {
      if (this.total <= this.maxWeight) break;
      if (k === keep) continue;
      this.map.delete(k);
      this.total -= v.weight;
      this.onEvict?.(k, v.value);
    }
  }
}

// ── Windowing ───────────────────────────────────────────────────────────────

/**
 * Indices of a virtualised list to mount: the rows intersecting the viewport
 * plus `overscan` rows on each side. `[start, end)`.
 */
export function visibleRange(
  scrollTop: number,
  viewportHeight: number,
  rowHeight: number,
  count: number,
  overscan = 3,
): { start: number; end: number } {
  if (count <= 0 || rowHeight <= 0) return { start: 0, end: 0 };
  const first = Math.floor(Math.max(0, scrollTop) / rowHeight);
  const last = Math.ceil((Math.max(0, scrollTop) + Math.max(0, viewportHeight)) / rowHeight);
  return {
    start: Math.max(0, first - overscan),
    end: Math.min(count, Math.max(last, first + 1) + overscan),
  };
}

/** The slide ids worth having around `index` (0-based): current, `ahead` after, `behind` before. */
export function prefetchWindow(
  manifest: Pick<PptxManifest, "slides">,
  index: number,
  ahead = 2,
  behind = 1,
): number[] {
  const out: number[] = [];
  const n = manifest.slides.length;
  const push = (i: number) => {
    if (i >= 0 && i < n) out.push(manifest.slides[i].slide_id);
  };
  push(index);
  for (let i = 1; i <= ahead; i++) push(index + i);
  for (let i = 1; i <= behind; i++) push(index - i);
  return out;
}

// ── Session ─────────────────────────────────────────────────────────────────

export interface FetchJsonResult {
  status: number;
  body: unknown;
}

export type FetchJson = (url: string, signal?: AbortSignal) => Promise<FetchJsonResult>;

export class StreamHttpError extends Error {
  readonly status: number;
  readonly body: unknown;

  constructor(status: number, body: unknown) {
    super(`office stream request failed: ${status}`);
    this.status = status;
    this.body = body;
  }

  get reason(): string | undefined {
    const b = this.body as { detail?: { reason?: string } } | null;
    return b?.detail?.reason;
  }
}

// ── Shared requests ─────────────────────────────────────────────────────────

/** The rejection a caller gets when its own AbortSignal fires. */
export function abortError(): Error {
  if (typeof DOMException === "function") {
    try {
      return new DOMException("The operation was aborted.", "AbortError");
    } catch {
      // Some runtimes ship DOMException without a constructor.
    }
  }
  const e = new Error("The operation was aborted.");
  e.name = "AbortError";
  return e;
}

export function isAbortError(e: unknown): boolean {
  return !!e && typeof e === "object" && (e as { name?: unknown }).name === "AbortError";
}

/**
 * One request that several callers wait on. The request runs under its own
 * AbortController, never under a caller's signal: one caller giving up must
 * not cancel what the others still wait for. Each caller's abort rejects only
 * that caller (with an AbortError); the request itself is aborted once every
 * caller has given up. A caller without a signal never gives up.
 */
export class SharedRequest<T> {
  readonly promise: Promise<T>;
  private readonly controller = new AbortController();
  private waiters = 0;
  private done = false;

  constructor(start: (signal: AbortSignal) => Promise<T>) {
    // `new Promise` turns a synchronous throw from `start` into a rejection.
    this.promise = new Promise<T>((resolve) => resolve(start(this.controller.signal)));
    const settle = () => {
      this.done = true;
    };
    // Abandoned requests reject with nobody listening: not an unhandled rejection.
    this.promise.then(settle, settle);
  }

  /** True once every waiter gave up and the request was aborted: start a new one. */
  get abandoned(): boolean {
    return this.controller.signal.aborted;
  }

  get settled(): boolean {
    return this.done;
  }

  join(signal?: AbortSignal): Promise<T> {
    if (signal?.aborted) return Promise.reject(abortError());
    if (!signal) {
      this.waiters++;
      return this.promise;
    }
    this.waiters++;
    return new Promise<T>((resolve, reject) => {
      let left = false;
      const onAbort = () => {
        if (left) return;
        left = true;
        reject(abortError());
        this.leave();
      };
      signal.addEventListener("abort", onAbort, { once: true });
      this.promise.then(
        (v) => {
          if (left) return;
          left = true;
          signal.removeEventListener("abort", onAbort);
          resolve(v);
        },
        (e) => {
          if (left) return;
          left = true;
          signal.removeEventListener("abort", onAbort);
          reject(e);
        },
      );
    });
  }

  private leave(): void {
    this.waiters--;
    if (this.waiters <= 0 && !this.done) this.controller.abort();
  }
}

export interface PptxSessionOptions {
  path: string;
  fetchJson: FetchJson;
  /** Server cap is 8. */
  maxSlidesPerRequest?: number;
  /** How many slides' IR to keep. */
  slideCacheSize?: number;
  /** Called when a token refresh finds the file was saved by someone else. */
  onRevisionChanged?: (next: PptxManifest, prev: PptxManifest) => void;
}

/**
 * One open streamed deck: the manifest, an LRU of slide IR, batched and
 * de-duplicated slide requests, and the token refresh. Nothing here touches
 * the DOM, WebGL or React.
 */
export class PptxSession {
  manifest: PptxManifest | null = null;
  readonly slides: LruCache<number, PptxStreamSlide>;
  private inflight = new Map<number, SharedRequest<Map<number, PptxStreamSlide>>>();
  private readonly max: number;

  private readonly opts: PptxSessionOptions;

  constructor(opts: PptxSessionOptions) {
    this.opts = opts;
    this.max = Math.max(1, Math.min(opts.maxSlidesPerRequest ?? 8, 8));
    this.slides = new LruCache(opts.slideCacheSize ?? 40);
  }

  static manifestUrl(path: string): string {
    return `/api/office/pptx/manifest?path=${encodeURIComponent(path)}`;
  }

  async open(signal?: AbortSignal): Promise<PptxManifest> {
    const res = await this.opts.fetchJson(PptxSession.manifestUrl(this.opts.path), signal);
    if (res.status !== 200) throw new StreamHttpError(res.status, res.body);
    this.manifest = res.body as PptxManifest;
    return this.manifest;
  }

  mediaUrl(mediaId: string): string {
    if (!this.manifest) throw new Error("PptxSession.mediaUrl before open()");
    return mediaUrl(this.manifest, mediaId);
  }

  cached(slideId: number): PptxStreamSlide | undefined {
    return this.slides.get(slideId);
  }

  /**
   * IR for `slideIds`, in the order asked, from the cache where possible.
   * Missing ones are fetched in requests of at most 8; a slide already being
   * fetched is awaited, not fetched twice. `signal` covers this call only: a
   * request another caller also waits on keeps going when this one aborts,
   * and is cancelled only when every caller waiting on it has aborted.
   */
  async getSlides(slideIds: number[], signal?: AbortSignal): Promise<PptxStreamSlide[]> {
    if (signal?.aborted) throw abortError();
    const live = (id: number) => {
      const r = this.inflight.get(id);
      return r && !r.abandoned ? r : undefined;
    };
    const missing = [...new Set(slideIds)].filter((id) => !this.slides.has(id) && !live(id));
    for (let i = 0; i < missing.length; i += this.max) {
      const batch = missing.slice(i, i + this.max);
      const req = new SharedRequest((s) => this.fetchBatch(batch, s, true));
      for (const id of batch) this.inflight.set(id, req);
      const clear = () => {
        for (const id of batch) if (this.inflight.get(id) === req) this.inflight.delete(id);
      };
      req.promise.then(clear, clear);
    }
    // Join every request before awaiting any, so this caller counts as a
    // waiter on all of them for as long as it waits.
    const pending = slideIds.map((id) => {
      const hit = this.slides.get(id);
      if (hit) return Promise.resolve(hit);
      const req = live(id);
      return req ? req.join(signal).then((got) => got.get(id) ?? this.slides.get(id)) : Promise.resolve(undefined);
    });
    const got = await Promise.all(pending);
    return got.filter((s): s is PptxStreamSlide => !!s);
  }

  private async fetchBatch(
    ids: number[],
    signal: AbortSignal | undefined,
    retry: boolean,
  ): Promise<Map<number, PptxStreamSlide>> {
    if (!this.manifest) throw new Error("PptxSession.getSlides before open()");
    const url =
      `/api/office/pptx/slides?t=${encodeURIComponent(this.manifest.token)}` +
      `&slide_ids=${ids.join(",")}`;
    const res = await this.opts.fetchJson(url, signal);
    if (res.status === 403 && retry && (res.body as any)?.detail?.reason === "token_expired") {
      await this.refreshToken(signal);
      return this.fetchBatch(ids, signal, false);
    }
    if (res.status !== 200) throw new StreamHttpError(res.status, res.body);
    const got = new Map<number, PptxStreamSlide>();
    for (const s of (res.body as PptxSlidesResponse).slides) {
      const id = s.slide.slide_id;
      if (typeof id === "number") {
        this.slides.set(id, s);
        got.set(id, s);
      }
    }
    return got;
  }

  /**
   * New token after expiry. Same object: only the token changes. Another
   * object (somebody saved): caches are dropped and `onRevisionChanged` fires,
   * since slide ids and contents may no longer match the old manifest.
   */
  async refreshToken(signal?: AbortSignal): Promise<PptxManifest> {
    const prev = this.manifest;
    const next = await this.open(signal);
    if (prev && prev.object_token !== next.object_token) {
      this.slides.clear();
      this.opts.onRevisionChanged?.(next, prev);
    }
    return next;
  }
}

// ── Bridging to the whole-deck renderer ─────────────────────────────────────

/**
 * A `PptxIR` the existing renderers accept, built from the manifest and the
 * slides loaded so far. Slides not loaded yet are empty placeholders with
 * their index and id, so slide counts, numbering and the slide list are
 * right from the first paint. `images[*].data_url` holds the media URL: both
 * the web WebGL loader and React Native `Image` take a URL there.
 */
export function assemblePptxIR(
  manifest: PptxManifest,
  loaded: (slideId: number) => PptxStreamSlide | undefined,
): PptxIR & { streamed: true; loaded_slide_ids: number[] } {
  const images: Record<string, PptxImage> = {};
  const loadedIds: number[] = [];
  const slides = manifest.slides.map((ref) => {
    const s = loaded(ref.slide_id);
    if (!s) return placeholderSlide(ref);
    loadedIds.push(ref.slide_id);
    for (const [key, img] of Object.entries(s.images)) {
      images[key] = { data_url: img.url, width_px: img.width_px, height_px: img.height_px };
    }
    return s.slide;
  });
  return {
    type: "pptx",
    title: manifest.title ?? "",
    slide_size: { width_px: manifest.slide_size.width_px, height_px: manifest.slide_size.height_px },
    theme: manifest.theme,
    slides,
    images,
    embedded_fonts: [],
    streamed: true,
    loaded_slide_ids: loadedIds,
  };
}

export function placeholderSlide(ref: PptxManifestSlide): PptxSlide & { slide_id: number; placeholder: true } {
  return {
    index: ref.index,
    slide_id: ref.slide_id,
    type: "slide",
    shapes: [],
    background: { type: "solid", color: "FFFFFF" },
    placeholder: true,
  };
}

/** Texture-cache key of an image: its media id when streamed, else the IR key. */
export function textureKey(imageKey: string, image: { media_id?: string } | undefined): string {
  return image?.media_id ? `m:${image.media_id}` : imageKey;
}
