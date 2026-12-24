/**
 * The library, fetched from the add-in's own site.
 *
 * **This is the only file in the add-in that touches the network, and it can
 * only ever GET a static file from the origin the pane itself was served
 * from.** `test/security.test.ts` holds both halves of that: no other file may
 * name `fetch`, and nothing here may carry an absolute URL, a request method or
 * a body. `SECURITY.md` says the same thing in prose. The add-in has no
 * backend, sends nothing anywhere, and never puts anything from the user's deck
 * into a request.
 *
 * Why it fetches at all: `docs/DESIGN.md` section 3 makes the catalogue static
 * files on Pages rather than a bundle, because the element markup and the parts
 * it carries come to about 16 MB across both sizes and the pane has to be
 * usable in about two seconds (section 11). The index is small and comes first;
 * an element's markup and the pictures it carries are fetched when somebody
 * actually inserts it.
 *
 * Everything fetched is cached for the session. A user who inserts the same
 * element twice pays for it once, and a part shared by two elements is fetched
 * once however many elements name it.
 */
import type { Catalogue, Element, Markup } from "../core/catalogue/types.js";
import { BUDGET, withTimeout } from "../host/timeout.js";
import type { Library } from "./steps.js";

/**
 * Where the catalogue sits, relative to the pane.
 *
 * Relative, and it must stay relative: an absolute URL here would be a request
 * to somewhere other than the add-in's own origin, which is the one thing the
 * security page promises never happens.
 */
const ROOT = "./catalogue";

/** The whole committed index: both sizes, and the version that stamps them. */
export interface Index {
  version: string;
  sizes: Record<string, Catalogue>;
}

/** A part of the catalogue, as the splice wants it: text for XML, bytes for the rest. */
export type Part = string | Uint8Array;

/** A part is XML when the package holds it as text. The harvest uses the same rule. */
function isText(path: string): boolean {
  return /\.(xml|rels)$/i.test(path);
}

/** The directory a size's files live under: `16:9` is not a legal path segment. */
export function dirOf(size: string): string {
  return size.replace(":", "x");
}

/**
 * Where an element's picture is, cut from the deck's print at deploy time by
 * `scripts/build-previews.mjs`.
 *
 * The name is derived from the element's id rather than hashed, so the
 * catalogue's own `version` has to be the cache key — without it a rebuilt
 * preview would sit behind whatever the browser cached the first time. See the
 * header of the build script for why a hash of the rendered bytes cannot go in
 * the committed index.
 *
 * The file may not be there: the previews are built, not committed, so a tree
 * where the build has not run has none. The tile treats that as a miss and
 * draws the landing ghost instead, which is why nothing here throws.
 */
export function previewUrl(size: string, id: string, version: string): string {
  return `${ROOT}/${dirOf(size)}/previews/${encodeURIComponent(id)}.png?v=${encodeURIComponent(version)}`;
}

/**
 * A GET the site ANSWERED, with a status that was not ok.
 *
 * The status is carried rather than only written into the message, because one
 * caller has to tell two failures apart and reading a number back out of a
 * sentence is not telling them apart. A `fetch` that never got a status at all
 * — a dropped connection, a proxy, a blocked origin — rejects with its own
 * error and is not one of these.
 */
class Refused extends Error {
  readonly status: number;
  constructor(path: string, status: number) {
    super(`ssf-slide-elements: ${path} answered ${status}`);
    this.status = status;
  }
}

/** Whether a failure was the site saying there is no such file, rather than not saying anything. */
function missing(e: unknown): boolean {
  return e instanceof Refused && e.status === 404;
}

/**
 * A fetch that ends.
 *
 * An insert locks the pane until its markup and parts have arrived, and a
 * connection that stalls rather than fails never answers either way: the pane
 * stayed on "Inserting…" for as long as the browser cared to wait. Every host
 * call already had a budget; this is the same one for the site's own files.
 */
function inTime<T>(path: string, work: () => Promise<T>): Promise<T> {
  return withTimeout(work(), BUDGET.fetch, `${path} to arrive`);
}

async function getText(path: string): Promise<string> {
  return inTime(path, async () => {
    const response = await fetch(path);
    if (!response.ok) throw new Refused(path, response.status);
    return response.text();
  });
}

async function getBytes(path: string): Promise<Uint8Array> {
  return inTime(path, async () => {
    const response = await fetch(path);
    if (!response.ok) throw new Refused(path, response.status);
    return new Uint8Array(await response.arrayBuffer());
  });
}

/** The index, fetched once. */
export async function loadIndex(): Promise<Index> {
  return JSON.parse(await getText(`${ROOT}/catalogue.json`)) as Index;
}

/**
 * Which library a deck of this shape should use, and what to say about it.
 *
 * `docs/DESIGN.md` section 3: two decks, one per slide size, and "a deck that
 * is neither 16:9 nor 4:3 (A4, 16:10, a custom size) borrows the nearest
 * library, scaled to fit, and the line under the pane's header says so". The
 * nearest is decided by ASPECT RATIO, because that is what decides whether an
 * element's proportions survive being scaled.
 *
 * Never refuses. A deck of an unusual shape still gets a library, because an
 * element that lands slightly scaled is worth more than a pane that will not
 * open on somebody's A4 report.
 */
export function libraryFor(index: Index, width: number, height: number): Library {
  const ratio = height > 0 ? width / height : 16 / 9;
  const sizes = Object.entries(index.sizes);
  if (sizes.length === 0) throw new Error("ssf-slide-elements: the catalogue index carries no libraries");
  let best = sizes[0] as [string, Catalogue];
  for (const entry of sizes) {
    const [, catalogue] = entry;
    const theirs = catalogue.height > 0 ? catalogue.width / catalogue.height : 0;
    const bestRatio = best[1].height > 0 ? best[1].width / best[1].height : 0;
    if (Math.abs(theirs - ratio) < Math.abs(bestRatio - ratio)) best = entry;
  }
  const [size, catalogue] = best;
  const exact = Math.abs((catalogue.width / catalogue.height - ratio) / ratio) < 0.01;
  return {
    size: catalogue.size,
    width: catalogue.width,
    height: catalogue.height,
    version: index.version,
    categories: catalogue.categories,
    elements: catalogue.elements,
    ...(exact ? {} : { borrowed: `${size} library, scaled to ${nameOfRatio(ratio)} slides.` }),
  };
}

/**
 * What to call a slide shape in a sentence.
 *
 * The two the design names by hand, then the ratio itself. A number is not
 * pretty, and it is honest: a user with a custom size recognises their own
 * deck in "1.50:1" where "custom" tells them nothing.
 */
export function nameOfRatio(ratio: number): string {
  if (Math.abs(ratio - 1.414) < 0.02) return "A4";
  if (Math.abs(ratio - 1.6) < 0.02) return "16:10";
  if (Math.abs(ratio - 16 / 9) < 0.02) return "16:9";
  if (Math.abs(ratio - 4 / 3) < 0.02) return "4:3";
  return `${ratio.toFixed(2)}:1`;
}

/**
 * The catalogue's own record of what each carried part IS.
 *
 * The splice declares a content type for every part it copies into the user's
 * package, and a part with none is a package PowerPoint refuses outright.
 */
export function carriedTypes(index: Index, size: string): Record<string, string> {
  return index.sizes[size]?.carried ?? {};
}

/**
 * The library theme's colour map for one size, which the "As in the library"
 * setting pins an element's scheme colours to (`docs/DESIGN.md` section 7).
 *
 * Empty for a size the index does not carry, and an empty map pins nothing:
 * the element keeps its scheme colours and follows the destination's theme,
 * which is the other setting. A missing map must degrade to the harmless
 * position, never to a colour invented here.
 */
export function themeColours(index: Index, size: string): Record<string, string> {
  return index.sizes[size]?.theme ?? {};
}

/** One element's markup and everything it needs, fetched and cached. */
export class Store {
  private readonly elements = new Map<string, Promise<Markup>>();
  private readonly parts = new Map<string, Promise<Part>>();

  constructor(private readonly size: string) {}

  /** The markup of one element, by its catalogue id. */
  markup(element: Element): Promise<Markup> {
    const key = element.id;
    const held = this.elements.get(key);
    if (held) return held;
    const path = `${ROOT}/${dirOf(this.size)}/elements/${encodeURIComponent(key)}.json`;
    const work = getText(path).then((text) => JSON.parse(text) as Markup);
    // Forgotten on failure, the way `part` below already does it. What this map
    // holds is a PROMISE, so a fetch that rejected stayed in it as a rejected
    // one: every later click on that tile was handed the same old failure back
    // without a request going out, and one bad minute made that element
    // un-insertable until the pane was closed. The rejection still reaches the
    // caller — this only stops it being the answer to every future ask.
    work.catch(() => this.elements.delete(key));
    this.elements.set(key, work);
    return work;
  }

  /**
   * One carried part, by the path the library knew it by.
   *
   * Answers undefined rather than throwing when the part is NOT THERE, because
   * that is what `PartStore` in the splice is documented to do — and the splice
   * turns it into a named refusal with the part's path in it, which is a better
   * sentence than a bare 404.
   *
   * Only for "not there". Every other failure is raised on, because they are
   * not the same fact and the splice's sentence is only true of one of them:
   * answering undefined for a 503 or a dropped connection told the user "the
   * catalogue has no part X, which this element needs" about a part the
   * catalogue does have, and sent them looking for a broken add-in instead of a
   * flaky minute. The forgetting below is unchanged and applies to both — the
   * next insert asks again either way.
   */
  async part(path: string): Promise<Part | undefined> {
    const held = this.parts.get(path);
    if (held) return held;
    const url = `${ROOT}/${dirOf(this.size)}/parts/${path.split("/").map(encodeURIComponent).join("/")}`;
    const work = isText(path) ? getText(url) : getBytes(url);
    this.parts.set(path, work);
    try {
      return await work;
    } catch (e) {
      // Forgotten, so a part missed because the network dropped is tried again
      // on the next insert rather than being remembered as absent forever.
      this.parts.delete(path);
      if (missing(e)) return undefined;
      throw e;
    }
  }
}
