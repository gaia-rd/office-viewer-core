// Per-slide co-editing state for PPTX (navi3 office-streaming, owner decision
// 2026-11-26: co-editing for all formats; pptx keyed by slide_id).
//
// Before: one Y.Map key held JSON of the WHOLE slides array, so every commit
// re-sent every slide (images included) and two people editing different
// slides overwrote each other's whole deck. Now: a Y.Map whose keys are
// slide ids and whose values are the JSON of ONE slide, holding only the
// slides somebody opened, plus an "order" entry for the slide list.
//
// Typed against a minimal `YMapLike` so this package stays dependency-free;
// a real `Y.Map<string>` satisfies it. Persistence is still the editor's save
// path; Yjs only carries the live edits.

export interface YMapLike<V> {
  get(key: string): V | undefined;
  set(key: string, value: V): unknown;
  delete(key: string): unknown;
  has(key: string): boolean;
  forEach(fn: (value: V, key: string) => void): void;
}

/** The Y.Map name. New name, so a client still writing the whole-array "slides" key is ignored rather than merged. */
export const PPTX_SLIDES_MAP = "pptx_slides_v2";
export const ORDER_KEY = "order";
const SLIDE_PREFIX = "s:";

export function slideKey(slideId: number | string): string {
  return SLIDE_PREFIX + String(slideId);
}

export function parseSlideKey(key: string): number | null {
  if (!key.startsWith(SLIDE_PREFIX)) return null;
  const n = Number(key.slice(SLIDE_PREFIX.length));
  return Number.isInteger(n) ? n : null;
}

type SlideLike = { slide_id?: number | null };

/**
 * Write to `map` only the slides whose JSON differs from what `map` holds,
 * plus the order when it changed. Slides without an id (added locally, not
 * saved yet) are skipped: their id is assigned on save. Returns the ids
 * written. Run it inside one `doc.transact` so peers see one update.
 */
export function writeChangedSlides(
  map: YMapLike<string>,
  slides: SlideLike[],
  opts: { onlyIds?: Iterable<number> } = {},
): number[] {
  const only = opts.onlyIds ? new Set(opts.onlyIds) : null;
  const written: number[] = [];
  for (const slide of slides) {
    const id = slide.slide_id;
    if (typeof id !== "number") continue;
    if (only && !only.has(id)) continue;
    const json = JSON.stringify(slide);
    if (map.get(slideKey(id)) !== json) {
      map.set(slideKey(id), json);
      written.push(id);
    }
  }
  const order = JSON.stringify(slides.map((s) => s.slide_id ?? null));
  if (map.get(ORDER_KEY) !== order) map.set(ORDER_KEY, order);
  return written;
}

/** Drop slides nobody has open any more (the local user closed them). */
export function forgetSlides(map: YMapLike<string>, slideIds: Iterable<number>): void {
  for (const id of slideIds) map.delete(slideKey(id));
}

/** `{ slide_id -> slide }` for every slide present in `map` whose JSON parses. */
export function readSlides<T extends SlideLike>(map: YMapLike<string>): Map<number, T> {
  const out = new Map<number, T>();
  map.forEach((value, key) => {
    const id = parseSlideKey(key);
    if (id === null) return;
    try {
      out.set(id, JSON.parse(value) as T);
    } catch {
      // A malformed peer value is ignored rather than wiping the slide.
    }
  });
  return out;
}

export function readOrder(map: YMapLike<string>): Array<number | null> | null {
  const raw = map.get(ORDER_KEY);
  if (!raw) return null;
  try {
    const v = JSON.parse(raw);
    return Array.isArray(v) ? v : null;
  } catch {
    return null;
  }
}

/**
 * Apply remote per-slide values to a local slides array: replace the slides
 * peers changed (by id), keep every other slide as it is locally. Slides the
 * map does not hold are untouched, which is what lets two users edit two
 * different slides at once. Returns the same array when nothing changed.
 */
export function mergeRemoteSlides<T extends SlideLike>(
  local: T[],
  remote: Map<number, T>,
  changedIds?: Iterable<number>,
): T[] {
  const changed = changedIds ? new Set(changedIds) : null;
  let touched = false;
  const next = local.map((s) => {
    const id = s.slide_id;
    if (typeof id !== "number") return s;
    if (changed && !changed.has(id)) return s;
    const r = remote.get(id);
    if (!r || JSON.stringify(r) === JSON.stringify(s)) return s;
    touched = true;
    return r;
  });
  return touched ? next : local;
}
