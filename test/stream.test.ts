import { describe, expect, test } from "vitest";
import { DocxSession, PptxSession, SharedRequest, collectUsedPptxImageRids, scaleShape } from "../src";
import type { FetchJson, PptxIR, PptxManifest, PptxShape } from "../src";

// A fetch that never settles on its own: each call is recorded with its
// signal and is resolved by the test, or rejected when its signal aborts
// (what a real fetch does).
function controllableFetch() {
  const calls: Array<{ url: string; signal?: AbortSignal; resolve: (body: unknown) => void }> = [];
  const fetchJson: FetchJson = (url, signal) =>
    new Promise((resolve, reject) => {
      calls.push({ url, signal, resolve: (body) => resolve({ status: 200, body }) });
      signal?.addEventListener("abort", () => {
        const e = new Error("aborted");
        e.name = "AbortError";
        reject(e);
      });
    });
  return { calls, fetchJson };
}

const manifest = {
  ok: true,
  format: "pptx",
  version: 1,
  file_bytes: 1,
  legacy_view_ok: true,
  path: "a.pptx",
  object_token: "1:x",
  writable: false,
  title: null,
  slide_size: { width_px: 960, height_px: 540, width_emu: 0, height_emu: 0 },
  theme: { colors: {}, font: "Calibri" },
  fonts: [],
  layouts: [],
  masters: [],
  slides: [],
  media: {},
  thumbnail: null,
  token: "tok",
  token_ttl_s: 600,
  media_url_template: "/api/office/media/{media_id}?t=tok",
} as unknown as PptxManifest;

const slideBody = (ids: number[]) => ({
  ok: true,
  slides: ids.map((id) => ({ slide: { index: id, slide_id: id, type: "slide", shapes: [] }, images: {} })),
});

const tick = () => new Promise((r) => setTimeout(r, 0));

describe("PptxSession.getSlides shared request", () => {
  test("one waiter aborts, the other still resolves and the fetch is not cancelled", async () => {
    const { calls, fetchJson } = controllableFetch();
    const session = new PptxSession({ path: "a.pptx", fetchJson });
    session.manifest = manifest;
    const a = new AbortController();
    const first = session.getSlides([1], a.signal);
    const second = session.getSlides([1]);
    expect(calls).toHaveLength(1);
    a.abort();
    await expect(first).rejects.toMatchObject({ name: "AbortError" });
    expect(calls[0].signal?.aborted).toBe(false);
    calls[0].resolve(slideBody([1]));
    const got = await second;
    expect(got.map((s) => s.slide.slide_id)).toEqual([1]);
  });

  test("the first caller's signal is not the request's signal", async () => {
    const { calls, fetchJson } = controllableFetch();
    const session = new PptxSession({ path: "a.pptx", fetchJson });
    session.manifest = manifest;
    const a = new AbortController();
    void session.getSlides([1], a.signal).catch(() => undefined);
    expect(calls[0].signal).not.toBe(a.signal);
  });

  test("both waiters abort: the fetch is cancelled and a later caller starts a new one", async () => {
    const { calls, fetchJson } = controllableFetch();
    const session = new PptxSession({ path: "a.pptx", fetchJson });
    session.manifest = manifest;
    const a = new AbortController();
    const b = new AbortController();
    const first = session.getSlides([1, 2], a.signal);
    const second = session.getSlides([2], b.signal);
    expect(calls).toHaveLength(1);
    a.abort();
    await expect(first).rejects.toMatchObject({ name: "AbortError" });
    expect(calls[0].signal?.aborted).toBe(false);
    b.abort();
    // Asked in the same turn as the last abort, before the aborted fetch has
    // settled: it must not join the abandoned request.
    const third = session.getSlides([2]);
    expect(calls).toHaveLength(2);
    await expect(second).rejects.toMatchObject({ name: "AbortError" });
    expect(calls[0].signal?.aborted).toBe(true);
    calls[1].resolve(slideBody([2]));
    expect((await third).map((s) => s.slide.slide_id)).toEqual([2]);
  });

  test("an already-aborted signal rejects at once without fetching", async () => {
    const { calls, fetchJson } = controllableFetch();
    const session = new PptxSession({ path: "a.pptx", fetchJson });
    session.manifest = manifest;
    const a = new AbortController();
    a.abort();
    await expect(session.getSlides([1], a.signal)).rejects.toMatchObject({ name: "AbortError" });
    expect(calls).toHaveLength(0);
  });
});

describe("DocxSession.getChunk shared request", () => {
  const docxManifest = {
    token: "tok",
    object_token: "1:x",
    chunks: [{ from: 0, to: 10, est_px: 100 }],
    media_url_template: "/api/office/media/{media_id}?t=tok",
  } as never;

  test("one waiter aborts, the other resolves; both abort cancels the fetch", async () => {
    const { calls, fetchJson } = controllableFetch();
    const session = new DocxSession({ path: "a.docx", fetchJson });
    session.manifest = docxManifest;
    const a = new AbortController();
    const first = session.getChunk(0, a.signal);
    const second = session.getChunk(0);
    expect(calls).toHaveLength(1);
    a.abort();
    await expect(first).rejects.toMatchObject({ name: "AbortError" });
    expect(calls[0].signal?.aborted).toBe(false);
    calls[0].resolve({ blocks: [{ index: 0, kind: "p", items: [] }] });
    expect(await second).toHaveLength(1);

    session.chunks.clear();
    const c = new AbortController();
    const d = new AbortController();
    const third = session.getChunk(0, c.signal);
    const fourth = session.getChunk(0, d.signal);
    expect(calls).toHaveLength(2);
    c.abort();
    d.abort();
    const fifth = session.getChunk(0);
    expect(calls).toHaveLength(3);
    await expect(third).rejects.toMatchObject({ name: "AbortError" });
    await expect(fourth).rejects.toMatchObject({ name: "AbortError" });
    expect(calls[1].signal?.aborted).toBe(true);
    calls[2].resolve({ blocks: [] });
    expect(await fifth).toEqual([]);
  });
});

describe("SharedRequest", () => {
  test("a join with an already-aborted signal rejects and does not count as a waiter", async () => {
    let seen: AbortSignal | undefined;
    const req = new SharedRequest<number>((s) => {
      seen = s;
      return new Promise(() => undefined);
    });
    const gone = new AbortController();
    gone.abort();
    await expect(req.join(gone.signal)).rejects.toMatchObject({ name: "AbortError" });
    const b = new AbortController();
    const live = req.join(b.signal);
    b.abort();
    await expect(live).rejects.toMatchObject({ name: "AbortError" });
    expect(seen?.aborted).toBe(true);
  }, 2000);

  test("a waiter without a signal keeps the request alive", async () => {
    let seen: AbortSignal | undefined;
    const req = new SharedRequest<number>((s) => {
      seen = s;
      return new Promise((r) => setTimeout(() => r(7), 5));
    });
    const a = new AbortController();
    const one = req.join(a.signal);
    const two = req.join();
    a.abort();
    await expect(one).rejects.toMatchObject({ name: "AbortError" });
    await tick();
    expect(seen?.aborted).toBe(false);
    expect(await two).toBe(7);
  });
});

describe("scaleShape", () => {
  const base: PptxShape = { type: "shape", x_px: 10, y_px: 20, width_px: 30, height_px: 40, rotation: 90 };

  test("passes flipH and flipV through", () => {
    expect(scaleShape({ ...base, flipH: true }, 2)).toMatchObject({ flipH: true, flipV: false, left: 20, rotation: 90 });
    expect(scaleShape({ ...base, flipV: true }, 2)).toMatchObject({ flipH: false, flipV: true });
  });

  test("absent flips are false", () => {
    expect(scaleShape(base, 1)).toMatchObject({ flipH: false, flipV: false });
  });
});

describe("collectUsedPptxImageRids", () => {
  test("counts inherited shapes, picture fills and SVG companions", () => {
    const ir = {
      slides: [
        {
          index: 1,
          type: "slide",
          shapes: [{ type: "picture", x_px: 0, y_px: 0, width_px: 1, height_px: 1, image_rid: "1.a", svg_image_rid: "1.s" }],
          inherited_shapes: [
            { type: "shape", x_px: 0, y_px: 0, width_px: 1, height_px: 1, fill: { type: "image", image_rid: "1.f" } },
            { type: "picture", x_px: 0, y_px: 0, width_px: 1, height_px: 1, image_rid: "1.l" },
          ],
        },
      ],
    } as unknown as PptxIR;
    expect([...collectUsedPptxImageRids(ir)].sort()).toEqual(["1.a", "1.f", "1.l", "1.s"]);
  });
});
