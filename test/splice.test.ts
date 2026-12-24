import { readFileSync } from "node:fs";
import JSZip from "jszip";
import { XMLSerializer } from "@xmldom/xmldom";
import { beforeAll, describe, expect, it } from "vitest";
// @ts-expect-error — plain .mjs with no types, shared with the scripts.
import { packageProblems } from "../scripts/package-integrity.mjs";
import { Pkg, harvest } from "../src/core/index.js";
import type { Catalogue, Element as CatalogueElement, Names } from "../src/core/index.js";
import { readShapeTags, TAG_CATALOGUE, TAG_ELEMENT } from "../src/core/pptx/tags.js";
import { A_NS, P_NS, R_NS, child, children, elements, parseXml, serializeXml } from "../src/core/pptx/xml.js";
import { removeElement, slidesHolding } from "../src/core/splice/remove.js";
import { highestShapeId, slideShapes, unionOf } from "../src/core/splice/shapes.js";
import { onlySlide, splice, type SpliceElement } from "../src/core/splice/splice.js";
import { makeDeck } from "./fixtures/deck.js";

/**
 * The splice, against the library the product actually ships.
 *
 * `docs/BACKLOG.md` asked for exactly this — "a sweep over every element in
 * the library into fixture decks, every package validated by the integrity
 * checker, on every commit" — and the entry was removed when the sweep shipped,
 * which is what that file does with work that lands. The synthetic cases below
 * prove each RULE in isolation; the
 * sweep proves the rules add up over 106 real elements the owner drew, which
 * between them carry tables, pictures, embedded objects, a chart with a
 * workbook behind it, groups, and tag parts PowerPoint wrote.
 *
 * The oracle is `scripts/package-integrity.mjs`, the same one CI runs, because
 * the question PowerPoint asks is binary and expensive: a package whose parts,
 * relationships and markup do not agree opens as "repaired", having silently
 * dropped whatever it decided to drop, in somebody's presentation.
 */

const NAMES = JSON.parse(readFileSync("template/names.en.json", "utf8")) as Names;

/** A destination deck: three ordinary slides, the middle one the user is on. */
function destination(): Promise<Uint8Array> {
  return makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }, { paragraphs: [["Third"]] }]);
}

type Parts = Map<string, string | Uint8Array>;

async function partsOf(bytes: Uint8Array): Promise<Parts> {
  const zip = await JSZip.loadAsync(bytes);
  const parts: Parts = new Map();
  for (const [name, file] of Object.entries(zip.files)) {
    if (file.dir) continue;
    const xml = name.endsWith(".xml") || name.endsWith(".rels");
    parts.set(name, xml ? await file.async("string") : await file.async("uint8array"));
  }
  return parts;
}

const problems = (parts: Parts): string[] => packageProblems(parts) as string[];

let library: { catalogue: Catalogue; parts: Map<string, Uint8Array | string> };

beforeAll(async () => {
  const pkg = await Pkg.open(new Uint8Array(readFileSync("template/library-16x9.pptx")));
  library = await harvest(pkg, { size: "16:9", names: NAMES });
}, 120_000);

/**
 * Either shipped library, harvested once.
 *
 * The 4:3 deck is a second 1.5 MB harvest, and two sweeps want it — memoised so
 * the second one costs nothing rather than a minute.
 */
const SIZES = ["16:9", "4:3"] as const;

let library43: { catalogue: Catalogue; parts: Map<string, Uint8Array | string> } | undefined;

async function libraryOf(size: "16:9" | "4:3"): Promise<{
  catalogue: Catalogue;
  parts: Map<string, Uint8Array | string>;
}> {
  if (size === "16:9") return library;
  library43 ??= await harvest(await Pkg.open(new Uint8Array(readFileSync("template/library-4x3.pptx"))), {
    size,
    names: NAMES,
  });
  return library43;
}

/** An element from the real library, by the id the catalogue gives it. */
function element(id: string): CatalogueElement {
  const found = library.catalogue.elements.find((e) => e.id === id);
  if (!found) throw new Error(`the library has no element "${id}"`);
  return found;
}

function asSplice(el: CatalogueElement): SpliceElement {
  return {
    id: el.id,
    name: el.name,
    kind: el.kind,
    box: el.box,
    landing: el.landing,
    markup: { xml: el.markup.xml, rels: el.markup.rels },
  };
}

/** The store the pane will be: a carried part's bytes, by the path the library knew. */
const store = (path: string): Promise<Uint8Array | string | undefined> => Promise.resolve(library.parts.get(path));

const CATALOGUE = { version: "test-version", carried: {} as Record<string, string> };

function catalogueFor(): {
  version: string;
  carried: Record<string, string>;
  theme: Record<string, string>;
  width: number;
  height: number;
} {
  return {
    version: CATALOGUE.version,
    carried: library.catalogue.carried,
    theme: library.catalogue.theme,
    // The LIBRARY deck's own slide, which is the space its elements' shapes are
    // drawn in. Taken from the harvested catalogue rather than written out, so
    // a case that harvests the 4:3 deck gets 4:3 here without saying so twice.
    width: library.catalogue.width,
    height: library.catalogue.height,
  };
}

async function spliceOne(
  el: CatalogueElement,
  options: { target?: "onto" | "new"; group?: boolean; slide?: number; colours?: "deck" | "library" } = {},
): ReturnType<typeof splice> {
  return splice({
    deck: await destination(),
    slide: options.slide ?? 1,
    element: asSplice(el),
    options: { target: options.target ?? "onto", group: options.group ?? true, colours: options.colours ?? "deck" },
    catalogue: catalogueFor(),
    store,
  });
}

/** A slide's shape tree, out of a package the caller still holds and may change. */
async function treeOf(pkg: Pkg, slidePath: string): Promise<Element> {
  const doc = await pkg.doc(slidePath);
  const cSld = child(doc.documentElement, P_NS, "cSld");
  const spTree = cSld ? child(cSld, P_NS, "spTree") : undefined;
  if (!spTree) throw new Error("the rebuilt slide has no shape tree");
  return spTree;
}

/** The rebuilt slide's shape tree, out of the package the splice produced. */
async function rebuiltTree(base64: string, slidePath: string): Promise<Element> {
  return treeOf(await Pkg.open(base64), slidePath);
}

function topLevelOf(spTree: Element): Element[] {
  const out: Element[] = [];
  for (const node of Array.from(spTree.childNodes)) {
    if (node.nodeType !== 1) continue;
    const el = node as Element;
    if (el.namespaceURI === P_NS && (el.localName === "nvGrpSpPr" || el.localName === "grpSpPr")) continue;
    out.push(el);
  }
  return out;
}

/**
 * Ungroup every top-level group on a slide, the way PowerPoint does it: the
 * group's shape children take its place in the tree and the group itself goes,
 * tag and all. Answers how many shapes were freed.
 *
 * A gesture rather than an API call, which is the point — nothing in the
 * add-in does this, and a user does it with one keystroke to get at a box
 * inside an element.
 */
async function ungroupTopLevel(pkg: Pkg, slidePath: string): Promise<number> {
  const spTree = await treeOf(pkg, slidePath);
  let freed = 0;
  for (const node of Array.from(spTree.childNodes)) {
    if (node.nodeType !== 1) continue;
    const shape = node as Element;
    if (shape.namespaceURI !== P_NS || shape.localName !== "grpSp") continue;
    for (const kid of Array.from(shape.childNodes)) {
      if (kid.nodeType !== 1) continue;
      const kidEl = kid as Element;
      if (kidEl.namespaceURI === P_NS && (kidEl.localName === "nvGrpSpPr" || kidEl.localName === "grpSpPr")) continue;
      spTree.insertBefore(kidEl, shape);
      freed += 1;
    }
    spTree.removeChild(shape);
  }
  return freed;
}

function everyShapeId(spTree: Element): string[] {
  const out: string[] = [];
  const walk = (node: Element): void => {
    if (node.namespaceURI === P_NS && node.localName === "cNvPr") out.push(node.getAttribute("id") ?? "");
    for (const kid of Array.from(node.childNodes)) if (kid.nodeType === 1) walk(kid as Element);
  };
  walk(spTree);
  return out;
}

describe("the library the sweep runs over", () => {
  it("is the deck the design says it is, so the sweep is not vacuous", () => {
    expect(library.catalogue.elements.length).toBe(106);
    expect(library.catalogue.elements.filter((e) => e.kind === "part").length).toBe(10);
    // The four part families the elements really carry. A sweep over a library
    // with no pictures and no embedded objects would prove far less than this
    // one does.
    const types = new Set(library.catalogue.elements.flatMap((e) => e.markup.rels.map((r) => r.type)));
    expect([...types].map((t) => t.split("/").pop()).sort()).toEqual(["chart", "image", "oleObject", "tags"]);
  });
});

describe("one element into a deck", () => {
  it("hands back a package that lists exactly the rebuilt slide", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el);
    expect(report.deckSlides).toBe(3);

    const out = await Pkg.open(report.base64);
    const listed = await out.slidePaths();
    // ONE, and it is the rebuild. Everything else is still in the zip and still
    // related from the presentation; it is merely unlisted, which is what probe
    // question 1 measured the host accepting.
    expect(listed).toEqual([report.slidePath]);
    expect(out.has("ppt/slides/slide1.xml")).toBe(true);
    expect(out.has("ppt/slides/slide2.xml")).toBe(true);
  });

  it("is a package the integrity checker finds nothing wrong with", async () => {
    const report = await spliceOne(element("hvid-kasse-2x1-vertikale"));
    const bytes = await (await Pkg.open(report.base64)).toBytes();
    expect(problems(await partsOf(bytes))).toEqual([]);
  });

  it("puts the element's shapes on the rebuilt slide and nowhere else", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el, { group: false });
    const spTree = await rebuiltTree(report.base64, report.slidePath);
    // The destination's own shape, plus the element's.
    expect(topLevelOf(spTree).length).toBe(1 + el.shapes);
    expect(report.shapes).toBe(el.shapes);
    expect(report.grouped).toBe(false);
  });

  it("gives every shape on the rebuilt slide an id of its own", async () => {
    // Two shapes sharing a `<p:cNvPr id>` is a slide PowerPoint opens with one
    // of them missing, and it is the first thing that goes wrong when markup is
    // moved between slides.
    const report = await spliceOne(element("hvid-kasse-2x1-vertikale"), { group: false });
    const ids = everyShapeId(await rebuiltTree(report.base64, report.slidePath));
    expect(ids.length).toBeGreaterThan(3);
    expect(new Set(ids).size).toBe(ids.length);

    // And the numbering starts at the NEXT one, not at some id past it. The
    // renumber is documented as answering "the first id still free", which a
    // caller splicing a second element onto the same slide carries on from;
    // a start that skipped a number would still be unique and would quietly
    // make that sentence false.
    const highestBefore = highestShapeId(await treeOf(await Pkg.open(await destination()), "ppt/slides/slide2.xml"));
    expect(highestBefore).toBeGreaterThan(0);
    const added = ids.map(Number).filter((id) => id > highestBefore);
    expect(added.length, "nothing on the rebuilt slide was renumbered").toBeGreaterThan(0);
    expect(Math.min(...added), "the element's ids do not carry on from the slide's highest").toBe(highestBefore + 1);
  });

  it("wraps the shapes in one group when asked, and tags the group", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el, { group: true });
    expect(report.grouped).toBe(true);
    expect(report.shapes).toBe(1);

    const out = await Pkg.open(report.base64);
    const tagged = await readShapeTags(out, report.slidePath);
    expect(tagged.map((t) => t.element)).toEqual([el.id]);
    expect(tagged[0]?.catalogue).toBe("test-version");

    const spTree = await rebuiltTree(report.base64, report.slidePath);
    const group = topLevelOf(spTree).find((s) => s.localName === "grpSp");
    expect(group, "the element did not land as a group").toBeDefined();
  });

  it("tags the shapes INSIDE the group too, so one ungroup does not lose the element", async () => {
    /**
     * Ungrouping is one gesture, and it destroys the group and the tag on it
     * together. Measured before this: a five-shape element, ungrouped, went
     * from one use of "hvid-kasse-1-stor" to an empty list — not in the deck at
     * all, with every one of its shapes still on the slide.
     *
     * While it is still a group the answer is unchanged, because the reader
     * stops at a tagged shape: one element, one use.
     */
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el, { group: true });
    const out = await Pkg.open(report.base64);
    expect((await readShapeTags(out, report.slidePath)).map((t) => t.element)).toEqual([el.id]);

    const pkg = await Pkg.open(report.base64);
    const freed = await ungroupTopLevel(pkg, report.slidePath);
    expect(freed, "the element did not land as a group with shapes in it").toBe(el.shapes);

    const after = await Pkg.open(await pkg.toBytes());
    const tagged = await readShapeTags(after, report.slidePath);
    expect(tagged.length, "the ungrouped shapes lost the mark that finds them").toBe(el.shapes);
    expect(new Set(tagged.map((t) => t.element))).toEqual(new Set([el.id]));
    expect(packageProblems(await partsOf(await after.toBytes()))).toEqual([]);
  });

  it("tags every shape when they land loose, so the deck can still be read back", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el, { group: false });
    const out = await Pkg.open(report.base64);
    const tagged = await readShapeTags(out, report.slidePath);
    expect(tagged.length).toBe(el.shapes);
    expect(new Set(tagged.map((t) => t.element))).toEqual(new Set([el.id]));
  });

  it("refuses a slide number the deck does not have, by name", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    await expect(spliceOne(el, { slide: 7 })).rejects.toThrow(/slide 8 is not in this deck, which has 3/);
    await expect(spliceOne(el, { slide: -1 })).rejects.toThrow(/is not in this deck/);
    // The boundary itself. `slide` is an INDEX, so in a three-slide deck the
    // first number that is not there is 3, and it is the only one a check
    // written one off would let through: `paths[3]` is undefined, and the
    // splice would carry on with it as if it were a part name.
    await expect(spliceOne(el, { slide: 3 })).rejects.toThrow(/slide 4 is not in this deck, which has 3/);
    await expect(spliceOne(el, { slide: 2 }), "the last slide is in the deck").resolves.toBeDefined();
  });

  it("refuses an element whose carried part the store does not hold, rather than shipping a dangling reference", async () => {
    const el = element("en-kasse");
    expect(el.markup.rels.length).toBeGreaterThan(0);
    await expect(
      splice({
        deck: await destination(),
        slide: 1,
        element: asSplice(el),
        options: { target: "onto", group: true, colours: "deck" },
        catalogue: catalogueFor(),
        store: () => Promise.resolve(undefined),
      }),
    ).rejects.toThrow(/the catalogue has no part/);
  });
});

describe("what the element brings with it", () => {
  it("copies a picture under a name the destination is not using, and declares it", async () => {
    // `en-kasse` carries an embedded object and the picture PowerPoint draws in
    // its place: two relationships, two parts, one of them binary.
    const el = element("en-kasse");
    const report = await spliceOne(el);
    expect(report.parts).toBeGreaterThanOrEqual(2);

    const out = await Pkg.open(report.base64);
    const rels = await out.doc(Pkg.relsPathFor(report.slidePath));
    const targets = elements(rels, "http://schemas.openxmlformats.org/package/2006/relationships", "Relationship").map(
      (r) => r.getAttribute("Target") ?? "",
    );
    const carried = targets.filter((t) => t.includes("/media/") || t.includes("/embeddings/"));
    expect(carried.length).toBeGreaterThanOrEqual(2);
    for (const target of carried) {
      const path = out.resolved(report.slidePath, target);
      expect(out.has(path), `${path} is not in the package`).toBe(true);
      expect(await out.contentTypeOf(path), `${path} has no content type`).toBeDefined();
    }
  });

  it("carries a chart's own workbook and repoints the chart at the copy", async () => {
    const el = library.catalogue.elements.find((e) => e.markup.rels.some((r) => r.type.endsWith("/chart")));
    expect(el, "the library no longer has a chart to test with").toBeDefined();
    const report = await spliceOne(el as CatalogueElement);

    const out = await Pkg.open(report.base64);
    const charts = out.partNames().filter((n) => /^ppt\/charts\/chart\d+\.xml$/.test(n));
    expect(charts.length).toBe(1);
    const chart = charts[0] as string;
    // The chart's OWN relationship, rewritten to the workbook's new name in
    // this package rather than left pointing at the library's.
    const related = await out.relatedParts(chart);
    expect(related.length).toBe(1);
    expect(out.has(related[0] as string)).toBe(true);
    expect(problems(await partsOf(await out.toBytes()))).toEqual([]);
  });

  it("copies a shared part once when one element names it twice", async () => {
    const el = element("en-kasse");
    const report = await spliceOne(el);
    const out = await Pkg.open(report.base64);
    const media = out.partNames().filter((n) => n.startsWith("ppt/media/"));
    // The fixture deck carries none of its own, so every one here is the
    // element's, and a part copied twice would show up as two.
    expect(media.length).toBe(new Set(media).size);
  });
});

describe("as a new slide", () => {
  it("empties the slide it was cloned from, keeping its placeholders", async () => {
    const el = element("hvid-kasse-2x1-vertikale");
    const report = await spliceOne(el, { target: "new", group: true });
    const spTree = await rebuiltTree(report.base64, report.slidePath);
    const texts: string[] = [];
    const walk = (node: Element): void => {
      if (node.namespaceURI === A_NS && node.localName === "t") texts.push(node.textContent ?? "");
      for (const kid of Array.from(node.childNodes)) if (kid.nodeType === 1) walk(kid as Element);
    };
    walk(spTree);
    // "Second" was the destination slide's own text. A new slide does not carry it.
    expect(texts.join(" ")).not.toContain("Second");
  });

  /**
   * A slide's ANIMATIONS and its transition live in `<p:timing>` and
   * `<p:transition>`, which are siblings of `<p:cSld>` — not inside the shape
   * tree. `blank()` walks `spTreeOf`, so it never reached either, and nothing
   * in `src/` mentioned timing, spTgt, bldLst, bldP or transition at all.
   *
   * That is worse than a leftover. `highestShapeId` is read AFTER `blank()` has
   * deleted the shapes, so the maximum falls back to the kept placeholders and
   * `renumber()` re-issues exactly the ids that were just freed. A real slide's
   * title is id 2 or 3 and its content is 4, 5, 6…, so the surviving
   * `<p:spTgt spid="9"/>` does not dangle — it RE-BINDS to whatever the splice
   * inserts as id 9. An entrance animation authored for the user's deleted
   * shape then names the inserted element, and an entrance in the mainSeq means
   * the target is hidden until it runs: the user asks for an element on a new
   * slide and gets a slide that looks empty.
   *
   * Neither `packageProblems()` nor `test/package-valid.test.ts` reads
   * `<p:timing>`, so no gate in the repo could see it.
   */
  const animated = async (): Promise<Uint8Array> => {
    const deck = await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }]);
    const pkg = await Pkg.open(deck);
    const path = "ppt/slides/slide2.xml";
    const xml = await pkg.text(path);
    // A shape the user animated, and the timeline that names it by id — the
    // shape of it PowerPoint writes, plus a transition on the same slide.
    const shape =
      `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:sp>`;
    const timing =
      `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">` +
      `<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"/>` +
      `<p:prevCondLst/><p:nextCondLst/></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>` +
      `<p:bldLst><p:bldP spid="9" grpId="0"/></p:bldLst></p:timing>`;
    const target = `<p:tgtEl><p:spTgt spid="9"/></p:tgtEl>`;
    pkg.setText(
      path,
      xml
        .replace("</p:spTree>", `${shape}</p:spTree>`)
        .replace(
          "</p:sld>",
          `<p:transition spd="slow"><p:fade/></p:transition>${timing.replace("<p:bldLst>", `${target}<p:bldLst>`)}</p:sld>`,
        ),
    );
    return pkg.toBytes();
  };

  it("does not carry the previous slide's animations, which would re-bind to the inserted element", async () => {
    const report = await splice({
      deck: await animated(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const slide = await out.text(report.slidePath);
    expect(slide, "the timeline survived the blanking").not.toContain("<p:timing>");
    expect(slide, "the transition survived the blanking").not.toContain("<p:transition");
    // The sharp end: no surviving spid can name a shape the splice inserted.
    expect(slide).not.toContain('spid="9"');
  });

  it("KEEPS them on the slide the user is on, where their shapes are still there", async () => {
    /**
     * The pair case, and the reason the fix is `blank()` and not the clone.
     * "Onto this slide" rebuilds the user's own slide and keeps its shapes, so
     * ids are not freed and nothing re-binds — and the user's animations are
     * theirs. A fix that dropped `<p:timing>` from every rebuilt slide would
     * silently delete the animation work on every insert.
     */
    const report = await splice({
      deck: await animated(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const slide = await (await Pkg.open(report.base64)).text(report.slidePath);
    expect(slide, "the user's own animation was deleted by an insert").toContain("<p:timing>");
    expect(slide).toContain('spid="9"');
    expect(slide).toContain("<p:transition");
  });

  /**
   * The shape PowerPoint ACTUALLY writes, which the pair above does not have.
   *
   * The fixture above puts a bare `<p:transition>` straight under `<p:sld>`.
   * Real PowerPoint wraps a modern transition in `<mc:AlternateContent>` —
   * a `<mc:Choice Requires="p14">` carrying the p14 spelling and an
   * `<mc:Fallback>` carrying the plain one — so the direct child of `<p:sld>`
   * is `mc:AlternateContent` and a loop over direct children steps straight
   * over it.
   *
   * Measured on PowerPoint 16.0.20326.20158 on 2026-09-23: a slide inserted
   * "as a new slide" from a slide with a transition came back carrying
   * `<p:transition spd="slow" p14:dur="2000"><p:random/></p:transition>`
   * inside exactly that wrapper, while its `<p:timing>` — a plain direct
   * child — had been removed correctly. So half of what the changelog
   * promises was true and the gate could not see it, because the fixture
   * could not fail the way the real thing fails.
   *
   * The `<p:timing>` case is wrapped here TOO. That half is defensive rather
   * than measured: no capture of a wrapped timing has been taken, but the same
   * loop would miss it, and a surviving timeline re-binds to the inserted
   * element and hides it — which is the expensive failure, not the cosmetic
   * one.
   */
  const animatedModern = async (): Promise<Uint8Array> => {
    const deck = await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }]);
    const pkg = await Pkg.open(deck);
    const path = "ppt/slides/slide2.xml";
    const xml = await pkg.text(path);
    const shape =
      `<p:sp><p:nvSpPr><p:cNvPr id="9" name="Box"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr>` +
      `<p:spPr><a:xfrm><a:off x="100" y="100"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:sp>`;
    const timing =
      `<p:timing><p:tnLst><p:par><p:cTn id="1" dur="indefinite" restart="never" nodeType="tmRoot">` +
      `<p:childTnLst><p:seq concurrent="1" nextAc="seek"><p:cTn id="2" dur="indefinite" nodeType="mainSeq"/>` +
      `<p:prevCondLst/><p:nextCondLst/></p:seq></p:childTnLst></p:cTn></p:par></p:tnLst>` +
      `<p:bldLst><p:bldP spid="9" grpId="0"/></p:bldLst></p:timing>`;
    const target = `<p:tgtEl><p:spTgt spid="9"/></p:tgtEl>`;
    const mc = ` xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"`;
    const p14 = ` xmlns:p14="http://schemas.microsoft.com/office/powerpoint/2010/main"`;
    const wrappedTransition =
      `<mc:AlternateContent${mc}><mc:Choice${p14} Requires="p14">` +
      `<p:transition spd="slow" p14:dur="2000"><p:random/></p:transition></mc:Choice>` +
      `<mc:Fallback><p:transition spd="slow"><p:random/></p:transition></mc:Fallback></mc:AlternateContent>`;
    const wrappedTiming =
      `<mc:AlternateContent${mc}><mc:Choice${p14} Requires="p14">` +
      `${timing.replace("<p:bldLst>", `${target}<p:bldLst>`)}</mc:Choice>` +
      `<mc:Fallback>${timing}</mc:Fallback></mc:AlternateContent>`;
    pkg.setText(
      path,
      xml
        .replace("</p:spTree>", `${shape}</p:spTree>`)
        .replace("</p:sld>", `${wrappedTransition}${wrappedTiming}</p:sld>`),
    );
    return pkg.toBytes();
  };

  it("drops an animation and a transition PowerPoint wrapped in mc:AlternateContent", async () => {
    const report = await splice({
      deck: await animatedModern(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const slide = await out.text(report.slidePath);
    expect(slide, "a wrapped transition survived the blanking").not.toContain("<p:transition");
    expect(slide, "a wrapped timeline survived the blanking").not.toContain("<p:timing>");
    // The wrapper itself goes with them when nothing else is inside it, rather
    // than being left as an empty `<mc:AlternateContent/>` on every new slide.
    expect(slide, "an empty compatibility wrapper was left behind").not.toContain("AlternateContent");
    // The sharp end, same as the unwrapped case: no surviving spid can name a
    // shape the splice inserted.
    expect(slide).not.toContain('spid="9"');
  });

  it("KEEPS a wrapped animation and transition on the slide the user is on", async () => {
    const report = await splice({
      deck: await animatedModern(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const slide = await (await Pkg.open(report.base64)).text(report.slidePath);
    expect(slide, "the user's own wrapped animation was deleted by an insert").toContain("<p:timing>");
    expect(slide).toContain("<p:transition");
    expect(slide).toContain('spid="9"');
  });

  it("does not carry the previous slide's speaker notes", async () => {
    const deck = await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]], notes: "private note" }]);
    const report = await splice({
      deck,
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const related = await out.relatedParts(report.slidePath);
    expect(related.filter((p) => p.startsWith("ppt/notesSlides/"))).toEqual([]);
  });
});

describe("the sweep: every element in the 16:9 library", () => {
  it("splices into a real deck without a single package problem, and never repeats a shape id", async () => {
    // The id half is HERE rather than on one element, and that is the whole
    // reason it means anything. The fixture destination's shapes are numbered
    // 1, 2 and 9; a single library element chosen to test against may use none
    // of those, so a check on one element passes whether or not the splice
    // renumbers anything. Across all 106 it does not: the collision is real,
    // and switching the renumber off turns this red.
    const deck = await destination();
    const failures: string[] = [];
    let collisionsPossible = 0;
    for (const el of library.catalogue.elements) {
      try {
        const report = await splice({
          deck,
          slide: 1,
          element: asSplice(el),
          options: { target: "onto", group: true, colours: "deck" },
          catalogue: catalogueFor(),
          store,
        });
        const found = problems(await partsOf(await (await Pkg.open(report.base64)).toBytes()));
        if (found.length) failures.push(`${el.id}: ${found.slice(0, 3).join("; ")}`);

        const authored = [...el.markup.xml.matchAll(/<p:cNvPr id="(\d+)"/g)].map((m) => Number(m[1]));
        if (authored.some((n) => n === 1 || n === 2 || n === 9)) collisionsPossible += 1;
        const ids = everyShapeId(await rebuiltTree(report.base64, report.slidePath));
        if (new Set(ids).size !== ids.length) failures.push(`${el.id}: two shapes share an id`);
      } catch (e) {
        failures.push(`${el.id}: threw ${e instanceof Error ? e.message : String(e)}`);
      }
    }
    expect(failures).toEqual([]);
    // The vacuity guard on the guard: if no element in the library shares an id
    // with the destination, the check above proves nothing and should be
    // rewritten rather than trusted.
    expect(collisionsPossible, "no library element collides with the fixture's ids").toBeGreaterThan(0);
  }, 600_000);

  it("leaves every element's own tag on the slide, so the deck reads back", async () => {
    const deck = await destination();
    const missing: string[] = [];
    for (const el of library.catalogue.elements.slice(0, 20)) {
      const report = await splice({
        deck,
        slide: 1,
        element: asSplice(el),
        options: { target: "onto", group: true, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      });
      const out = await Pkg.open(report.base64);
      const tagged = await readShapeTags(out, report.slidePath);
      if (!tagged.some((t) => t.element === el.id)) missing.push(el.id);
    }
    expect(missing).toEqual([]);
  }, 300_000);

  it("never leaves a placeholder claim on a spliced shape", async () => {
    // A library shape claiming to BE the destination's body would inherit the
    // layout's geometry and jump away from where it was landed.
    const deck = await destination();
    const claims: string[] = [];
    for (const el of library.catalogue.elements.slice(0, 30)) {
      const report = await splice({
        deck,
        slide: 1,
        element: asSplice(el),
        options: { target: "onto", group: false, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      });
      const spTree = await rebuiltTree(report.base64, report.slidePath);
      const added = topLevelOf(spTree).slice(1);
      for (const shape of added) {
        const found = parseXml(`<w>${new XMLSerializer().serializeToString(shape as never)}</w>`);
        if (elements(found, P_NS, "ph").length > 0) claims.push(el.id);
      }
    }
    expect(claims).toEqual([]);
  }, 300_000);
});

describe("the tag keys the deck is read back by", () => {
  it("are the ones the design names, uppercase", () => {
    expect(TAG_ELEMENT).toBe("SSF_SLIDE_ELEMENT");
    expect(TAG_CATALOGUE).toBe("SSF_SLIDE_ELEMENTS_CATALOGUE");
  });
});

describe("the package Undo hands back", () => {
  it("carries the user's own slide, byte for byte, with only that one listed", async () => {
    const deck = await destination();
    const { base64, path } = await onlySlide(deck, 1);
    const out = await Pkg.open(base64);
    expect(await out.slidePaths()).toEqual([path]);
    expect(path).toBe("ppt/slides/slide2.xml");

    // Nothing is rebuilt and nothing is cloned: the slide that comes back is
    // the one the user had, which is the whole point of an undo. Compared as
    // TEXT against the same slide in the deck it came from.
    const before = await Pkg.open(deck);
    expect(await out.text(path)).toBe(await before.text(path));
    expect(problems(await partsOf(await out.toBytes()))).toEqual([]);
  });

  it("refuses a slide number the deck does not have, by name", async () => {
    await expect(onlySlide(await destination(), 9)).rejects.toThrow(/slide 10 is not in this deck, which has 3/);
  });
});

/**
 * A content placeholder with three paragraphs, as a slide the user has typed
 * into carries one.
 *
 * The fixture's ordinary body shape states no `<p:ph>`, so it is NOT a
 * placeholder and `blank()` removes it whole. That is what made the first
 * version of the case below vacuous: it asserted that "Line two" was gone from
 * a slide the emptying code had never looked at, and passed because the entire
 * shape had been deleted. The thirteen lines that empty a placeholder had never
 * run.
 *
 * The first paragraph carries `<a:pPr>` and `<a:endParaRPr>` because the rule
 * is that they STAY — they are the paragraph's own formatting, and an emptied
 * placeholder that lost them no longer looks like itself.
 *
 * It is a TITLE rather than a body, and that is the only shape of placeholder
 * this case can be written with. A whole-slide element sweeps the empty content
 * placeholders it lands over (section 6), so a body one is emptied by `blank`
 * and then removed by the sweep a moment later — both correct, and between them
 * they leave nothing to look at. Section 6 says the title stays.
 */
const PLACEHOLDER_TITLE =
  `<p:sp><p:nvSpPr><p:cNvPr id="40" name="Titelplaceholder 40"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/>` +
  `<a:p><a:pPr lvl="0"/><a:r><a:rPr lang="da-DK"/><a:t>Linje et</a:t></a:r><a:endParaRPr lang="da-DK"/></a:p>` +
  `<a:p><a:r><a:rPr lang="da-DK"/><a:t>Linje to</a:t></a:r></a:p>` +
  `<a:p><a:r><a:rPr lang="da-DK"/><a:t>Linje tre</a:t></a:r></a:p>` +
  `</p:txBody></p:sp>`;

/** An empty content placeholder: the "Click to add text" ghost a whole-slide element lands over. */
const PLACEHOLDER_GHOST =
  `<p:sp><p:nvSpPr><p:cNvPr id="41" name="Tom pladsholder 41"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" idx="1"/></p:nvPr></p:nvSpPr><p:spPr/>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="da-DK"/></a:p></p:txBody></p:sp>`;

/** The same placeholder with the user's own text in it, which is content rather than a ghost. */
const PLACEHOLDER_TYPED =
  `<p:sp><p:nvSpPr><p:cNvPr id="42" name="Udfyldt pladsholder 42"/><p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
  `<p:nvPr><p:ph type="body" idx="2"/></p:nvPr></p:nvSpPr><p:spPr/>` +
  `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="da-DK"/><a:t>Noget jeg har skrevet</a:t></a:r></a:p>` +
  `</p:txBody></p:sp>`;

/** A top-level shape by the name in its `<p:cNvPr>`. */
function namedIn(spTree: Element, name: string): Element | undefined {
  return topLevelOf(spTree).find((shape) =>
    Array.from(shape.childNodes).some(
      (node) => node.nodeType === 1 && child(node as Element, P_NS, "cNvPr")?.getAttribute("name") === name,
    ),
  );
}

describe("the ghosts a whole-slide element lands over", () => {
  it("takes the empty content placeholders off and leaves the ones with text in them", async () => {
    /**
     * `docs/DESIGN.md` section 6, and it had never actually run: the two lines
     * that remove a ghost were reached by nothing, because no fixture slide
     * carried an empty content placeholder. `emptyBodyPlaceholders` was tested
     * as a pure function over hand-written markup, which is not the same as the
     * splice removing one from a deck.
     *
     * Three placeholders, three answers: the empty one goes, the one the user
     * typed into is CONTENT and stays, and the title stays whatever is in it.
     */
    const deck = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [["Second"]], shapes: [PLACEHOLDER_TITLE, PLACEHOLDER_GHOST, PLACEHOLDER_TYPED] },
    ]);
    const el = element("hvid-kasse-2x1-vertikale");
    expect(el.kind, "this case needs a whole-slide element").toBe("slide");
    const report = await splice({
      deck,
      slide: 1,
      element: asSplice(el),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(report.placeholders, "no ghost was reported removed").toBe(1);

    const spTree = await rebuiltTree(report.base64, report.slidePath);
    expect(namedIn(spTree, "Tom pladsholder 41"), "the ghost was left on the slide").toBeUndefined();
    expect(
      namedIn(spTree, "Udfyldt pladsholder 42"),
      "a placeholder the user had typed into was removed",
    ).toBeDefined();
    expect(namedIn(spTree, "Titelplaceholder 40"), "the title was removed").toBeDefined();
    const xml = new XMLSerializer().serializeToString(spTree as never);
    expect(xml).toContain("Noget jeg har skrevet");
    expect(problems(await partsOf(await (await Pkg.open(report.base64)).toBytes()))).toEqual([]);
  });

  it("reports none when the slide it lands on has no ghost", async () => {
    // The counter is evidence the pane shows, so it has to be a count and not a
    // flag: a slide with nothing to remove must report zero rather than one.
    const report = await spliceOne(element("hvid-kasse-2x1-vertikale"));
    expect(report.placeholders).toBe(0);
  });
});

describe("what the destination slide already held", () => {
  // `report.held` is what the footer's "Move to a new slide" is decided on
  // (`docs/DESIGN.md` section 6). Reported by the splice because the splice has
  // the bytes open already; asking again in the pane would read the deck twice.

  it("counts what is on the slide the request named", async () => {
    const report = await spliceOne(element("hvid-kasse-2x1-vertikale"));
    expect(report.held).toBe(1);
  });

  it("counts nothing on a slide that holds only its own title", async () => {
    // The ordinary destination: a title and an empty body. Neither is something
    // a whole-slide element covers, so there is nothing to offer to move off.
    const deck = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [], title: "Just a heading", noBody: true },
    ]);
    const report = await splice({
      deck,
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(report.held).toBe(0);
  });

  it("counts the slide the user was on even when the element lands as a new one", async () => {
    // "As a new slide" clones the destination and BLANKS the clone, so a count
    // taken after that would be zero every time. It is the user's own slide the
    // number is about, and it is read before anything is cloned.
    const onto = await spliceOne(element("hvid-kasse-2x1-vertikale"), { target: "onto" });
    const asNew = await spliceOne(element("hvid-kasse-2x1-vertikale"), { target: "new" });
    expect(asNew.held).toBe(onto.held);
    expect(asNew.held).toBeGreaterThan(0);
  });
});

describe("as a new slide, in detail", () => {
  it("keeps a placeholder but empties every paragraph in it", async () => {
    // A `<p:txBody>` with no `<a:p>` at all is schema-invalid and PowerPoint
    // reports the file as damaged without naming the part, so the first
    // paragraph is emptied rather than removed.
    const deck = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [["Second"]], shapes: [PLACEHOLDER_TITLE] },
    ]);
    const report = await splice({
      deck,
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const spTree = await rebuiltTree(report.base64, report.slidePath);

    // The placeholder is STILL THERE. Without this the rest of the case passes
    // on a slide the emptying code never touched, which is how it read before.
    const placeholder = namedIn(spTree, "Titelplaceholder 40");
    expect(placeholder, "the placeholder was removed rather than emptied").toBeDefined();
    const txBody = child(placeholder as Element, P_NS, "txBody");
    expect(txBody, "the placeholder lost its text body").toBeDefined();

    // Exactly one paragraph, and it is the first one: a `<p:txBody>` with none
    // is the file PowerPoint calls damaged without naming the part.
    const paragraphs = children(txBody as Element, A_NS, "p");
    expect(paragraphs).toHaveLength(1);
    const first = paragraphs[0] as Element;
    expect(children(first, A_NS, "r"), "a run survived the emptying").toHaveLength(0);
    expect(child(first, A_NS, "pPr"), "the paragraph's own formatting went with the runs").toBeDefined();
    expect(child(first, A_NS, "endParaRPr"), "the end-paragraph properties went with the runs").toBeDefined();

    const xml = new XMLSerializer().serializeToString(spTree as never);
    for (const typed of ["Linje et", "Linje to", "Linje tre"]) expect(xml).not.toContain(typed);
    // The shape that is NOT a placeholder goes whole, which is the other half
    // of the same loop.
    expect(namedIn(spTree, "Body"), "a shape claiming no placeholder was kept").toBeUndefined();
    expect(problems(await partsOf(await (await Pkg.open(report.base64)).toBytes()))).toEqual([]);
  });

  it("empties the paragraph of its runs and leaves everything that is not an element alone", async () => {
    /**
     * A slide's XML does not have to be one line. PowerPoint writes it that
     * way, and plenty of the tools a deck passes through do not: an exported,
     * pretty-printed or tool-touched slide carries whitespace between an
     * `<a:p>`'s own children, and a comment or a processing instruction is
     * legal there too.
     *
     * The emptying pass removes RUNS, which are elements. A loop that stopped
     * telling a node kind from an element would hand a text node to the same
     * `removeChild` and take the rest of the paragraph's contents with the
     * runs — silently, because the file it produces is still valid and still
     * opens.
     */
    const noisy =
      `<p:sp><p:nvSpPr><p:cNvPr id="60" name="Stoejende placeholder 60"/>` +
      `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
      `<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr>\n  <p:spPr/>` +
      `<p:txBody><a:bodyPr/><a:lstStyle/>\n  <a:p>\n    <a:pPr lvl="0"/>\n` +
      `    <!-- ssf: a comment between the paragraph's own children -->\n` +
      `    <?ssf-note skrevet af et andet vaerktoej?>\n` +
      `    <a:r><a:rPr lang="da-DK"/><a:t>Linje et</a:t></a:r><a:endParaRPr lang="da-DK"/>\n  </a:p>\n` +
      `  <a:p><a:r><a:rPr lang="da-DK"/><a:t>Linje to</a:t></a:r></a:p>\n</p:txBody></p:sp>`;
    const report = await splice({
      deck: await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]], shapes: [noisy] }]),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const spTree = await rebuiltTree(report.base64, report.slidePath);
    const placeholder = namedIn(spTree, "Stoejende placeholder 60");
    expect(placeholder, "the placeholder was removed rather than emptied").toBeDefined();
    const txBody = child(placeholder as Element, P_NS, "txBody");
    const paragraphs = children(txBody as Element, A_NS, "p");
    expect(paragraphs).toHaveLength(1);
    const first = new XMLSerializer().serializeToString(paragraphs[0] as never);

    // The runs are gone, which is what the pass is for.
    expect(first, "a run survived the emptying").not.toContain("Linje et");
    // Everything in the paragraph that is not an element is still there.
    expect(first, "the emptying took a comment with the runs").toContain("ssf: a comment");
    expect(first, "the emptying took a processing instruction with the runs").toContain("ssf-note");
    expect(first, "the emptying took the paragraph's whitespace with the runs").toContain("\n");
    expect(problems(await partsOf(await (await Pkg.open(report.base64)).toBytes()))).toEqual([]);
  });

  it("keeps only DrawingML's own paragraph properties, not an element of the same name from elsewhere", async () => {
    // The pass keeps `<a:pPr>` and `<a:endParaRPr>` and takes everything else
    // out of the paragraph, and the NAMESPACE is half of that rule. The
    // grouping operator of 2026-09-24 found nothing held it: moving the
    // brackets so the namespace test covered `pPr` alone survived the whole
    // suite, and kept any foreign `endParaRPr` as if it were the paragraph's
    // own formatting.
    const foreign =
      `<p:sp><p:nvSpPr><p:cNvPr id="61" name="Fremmed placeholder 61"/>` +
      `<p:cNvSpPr><a:spLocks noGrp="1"/></p:cNvSpPr>` +
      `<p:nvPr><p:ph type="title"/></p:nvPr></p:nvSpPr><p:spPr/>` +
      `<p:txBody><a:bodyPr/><a:lstStyle/><a:p><a:pPr lvl="0"/>` +
      `<a:r><a:rPr lang="da-DK"/><a:t>Linje et</a:t></a:r>` +
      `<x:endParaRPr xmlns:x="urn:ssf-test"/><a:endParaRPr lang="da-DK"/></a:p></p:txBody></p:sp>`;
    const report = await splice({
      deck: await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]], shapes: [foreign] }]),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const spTree = await rebuiltTree(report.base64, report.slidePath);
    const placeholder = namedIn(spTree, "Fremmed placeholder 61");
    expect(placeholder, "the placeholder was removed rather than emptied").toBeDefined();
    const paragraph = children(child(placeholder as Element, P_NS, "txBody") as Element, A_NS, "p")[0] as Element;
    const kept = Array.from(paragraph.childNodes)
      .filter((n) => n.nodeType === 1)
      .map((n) => `${(n as Element).namespaceURI === A_NS ? "a" : "foreign"}:${(n as Element).localName}`);
    expect(kept).toEqual(["a:pPr", "a:endParaRPr"]);
  });

  it("leaves the deck's own slides untouched, and only re-serialises the one it read", async () => {
    // The splice only ever ADDS a slide to the package it hands over. The
    // user's own slides are unlisted, never edited: if that stopped being true,
    // the undo above would be putting back a slide the splice had changed.
    //
    // Two of the three come back byte-identical. The THIRD does not, and the
    // reason is worth writing down rather than relaxing the test over: the
    // splice parses the slide the user is on to find its title placeholder, and
    // every parsed part is written back when the package is serialised. What
    // comes back differs only in how an empty element is spelled — the fixture
    // writes `<p:nvPr></p:nvPr>` and the serialiser writes `<p:nvPr/>` — which
    // is the same XML. It reaches nobody either way, because an unlisted slide
    // is not what PowerPoint imports.
    const deck = await destination();
    const before = await Pkg.open(deck);
    const asXml = (xml: string): string => serializeXml(parseXml(xml));
    for (const target of ["onto", "new"] as const) {
      const report = await splice({
        deck,
        slide: 1,
        element: asSplice(element("hvid-kasse-2x1-vertikale")),
        options: { target, group: true, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      });
      const out = await Pkg.open(report.base64);
      for (const path of ["ppt/slides/slide1.xml", "ppt/slides/slide3.xml"]) {
        expect(await out.text(path), `${target} changed ${path}`).toBe(await before.text(path));
      }
      const read = "ppt/slides/slide2.xml";
      expect(asXml(await out.text(read)), `${target} changed ${read}`).toBe(asXml(await before.text(read)));
    }
  });
});

describe("what the splice refuses", () => {
  it("refuses a deck with no slides, rather than building a package with nothing in it", async () => {
    // `makeDeck([])` produces a presentation with an empty `<p:sldIdLst>`.
    await expect(
      splice({
        deck: await makeDeck([]),
        slide: 0,
        element: asSplice(element("hvid-kasse-2x1-vertikale")),
        options: { target: "onto", group: true, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      }),
    ).rejects.toThrow(/no slides to insert into/);
  });

  it("refuses a slide number that is not a whole one", async () => {
    await expect(spliceOne(element("hvid-kasse-2x1-vertikale"), { slide: 1.5 })).rejects.toThrow(/is not in this deck/);
  });

  it("refuses an element with no shapes in its markup", async () => {
    const empty = { ...asSplice(element("hvid-kasse-2x1-vertikale")), markup: { xml: "", rels: [] } };
    await expect(
      splice({
        deck: await destination(),
        slide: 1,
        element: empty,
        options: { target: "onto", group: true, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      }),
    ).rejects.toThrow(/has no shapes/);
  });
});

describe("where an element lands, through the whole splice", () => {
  it("puts a stamp top-right rather than where the library drew it", async () => {
    const stamp = library.catalogue.elements.find((e) => e.landing === "top-right");
    expect(stamp, "the library no longer has a stamp to test with").toBeDefined();
    const el = stamp as CatalogueElement;
    const report = await spliceOne(el, { group: false });
    // Right of the middle and in the top half: the rule, not the authored spot.
    expect(report.landed.x + report.landed.cx / 2).toBeGreaterThan(12192000 / 2);
    expect(report.landed.y).toBeLessThan(6858000 / 2);
  });

  it("centres a cursor element on the selected shape when the host named one", async () => {
    const cursor = library.catalogue.elements.find((e) => e.landing === "cursor");
    expect(cursor, "the library no longer has a cursor-landing element").toBeDefined();
    const selection = { x: 6000000, y: 3000000, cx: 400000, cy: 300000 };
    const report = await splice({
      deck: await destination(),
      slide: 1,
      element: asSplice(cursor as CatalogueElement),
      options: { target: "onto", group: false, colours: "deck" },
      catalogue: catalogueFor(),
      store,
      selection,
    });
    const centre = { x: report.landed.x + report.landed.cx / 2, y: report.landed.y + report.landed.cy / 2 };
    expect(Math.abs(centre.x - (selection.x + selection.cx / 2))).toBeLessThan(20000);
    expect(Math.abs(centre.y - (selection.y + selection.cy / 2))).toBeLessThan(20000);
  });

  it("moves the shapes to where it says it landed them", async () => {
    // The report is what the pane shows and the suite asserts; if the markup
    // and the report could disagree, every landing test above would be about
    // arithmetic nobody applied.
    const stamp = library.catalogue.elements.find((e) => e.landing === "top-right") as CatalogueElement;
    const report = await spliceOne(stamp, { group: false });
    const spTree = await rebuiltTree(report.base64, report.slidePath);
    const added = topLevelOf(spTree).slice(1);
    const xs = added
      .map((shape) => {
        const found = parseXml(`<w>${new XMLSerializer().serializeToString(shape as never)}</w>`);
        return Number(elements(found, A_NS, "off")[0]?.getAttribute("x") ?? NaN);
      })
      .filter((n) => Number.isFinite(n));
    expect(xs.length).toBeGreaterThan(0);
    expect(Math.min(...xs)).toBeGreaterThanOrEqual(report.landed.x - 1);
  });
});

describe("a slide whose placeholders hold something other than text", () => {
  /**
   * `blank()` implements "placeholders stay and are emptied, everything else
   * goes". It only knows how to empty a `<p:sp>` with a `<p:txBody>`.
   *
   * A content placeholder the user dropped a TABLE into is a
   * `<p:graphicFrame>`, and a picture placeholder is a `<p:pic>`. Both carry
   * their `<p:ph>` inside their own non-visual properties, so `placeholderIn`
   * calls them placeholders; neither has a `<p:txBody>`, so the emptying loop
   * passed over them and left them whole — on a slide that is supposed to be
   * new.
   *
   * Both shipped routes into `target: "new"` reach it: the tile menu's "Insert
   * as a new slide", and the footer's "Move to a new slide" — which is OFFERED
   * on `held > 0`, the very condition such content creates.
   */
  const SECRET = "HEMMELIG OMSAETNING";
  const HEADING = "The user's own heading";

  async function deckWithRichPlaceholders(): Promise<Uint8Array> {
    // A TITLE placeholder, because the pair of this is that an ordinary text
    // placeholder is still emptied rather than removed.
    const pkg = await Pkg.open(
      await makeDeck([
        { paragraphs: [["First"]] },
        { paragraphs: [["Second"]], title: HEADING },
        { paragraphs: [["Third"]] },
      ]),
    );
    const path = (await pkg.slidePaths())[1] as string;
    const doc = await pkg.doc(path);
    const cSld = child(doc.documentElement, P_NS, "cSld");
    const spTree = cSld ? child(cSld, P_NS, "spTree") : undefined;
    if (!spTree) throw new Error("the fixture slide has no spTree");

    const frame = parseXml(
      `<p:graphicFrame xmlns:p="${P_NS}" xmlns:a="${A_NS}">` +
        `<p:nvGraphicFramePr><p:cNvPr id="70" name="Brugerens tabel"/><p:cNvGraphicFramePr/>` +
        `<p:nvPr><p:ph idx="1"/></p:nvPr></p:nvGraphicFramePr>` +
        `<p:xfrm><a:off x="838200" y="1825625"/><a:ext cx="10515600" cy="2000000"/></p:xfrm>` +
        `<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/table">` +
        `<a:tbl><a:tr h="370840"><a:tc><a:txBody><a:bodyPr/><a:p><a:r><a:t>${SECRET}</a:t></a:r></a:p>` +
        `</a:txBody></a:tc></a:tr></a:tbl></a:graphicData></a:graphic></p:graphicFrame>`,
    ).documentElement;
    const picture = parseXml(
      `<p:pic xmlns:p="${P_NS}" xmlns:a="${A_NS}">` +
        `<p:nvPicPr><p:cNvPr id="71" name="Brugerens billede"/><p:cNvPicPr/>` +
        `<p:nvPr><p:ph type="pic" idx="2"/></p:nvPr></p:nvPicPr>` +
        `<p:blipFill><a:blip/><a:stretch/></p:blipFill>` +
        `<p:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="100" cy="100"/></a:xfrm></p:spPr></p:pic>`,
    ).documentElement;
    spTree.appendChild(doc.importNode(frame, true));
    spTree.appendChild(doc.importNode(picture, true));
    return pkg.toBytes();
  }

  it("does not carry the user's table onto a slide that is meant to be new", async () => {
    const report = await splice({
      deck: await deckWithRichPlaceholders(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const xml = serializeXml(await out.doc(report.slidePath));
    expect(xml, "the user's own figures arrived on the new slide").not.toContain(SECRET);
  });

  it("does not carry the user's picture placeholder either", async () => {
    const report = await splice({
      deck: await deckWithRichPlaceholders(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const xml = serializeXml(await out.doc(report.slidePath));
    expect(xml).not.toContain("Brugerens billede");
  });

  it("still empties an ordinary text placeholder rather than removing it", async () => {
    // The pair: "everything that is not a text placeholder goes" must not
    // become "every placeholder goes". A body placeholder is what the layout
    // draws its prompt into, and the new slide is meant to look like the
    // layout.
    const report = await splice({
      deck: await deckWithRichPlaceholders(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const xml = serializeXml(await out.doc(report.slidePath));
    expect(xml, "the title placeholder went with the two that hold content").toContain('<p:ph type="title"');
    expect(xml, "and it arrived emptied, not carrying the old slide's heading").not.toContain(HEADING);
  });
});

describe("a deck whose slide size is not the library's", () => {
  /**
   * `docs/DESIGN.md` section 3: a deck of another shape "borrows the nearest
   * library, scaled to fit". The catalogue's boxes are FRACTIONS of the library
   * slide, and the element's shapes carry the library deck's ABSOLUTE EMU — so
   * the frame those shapes are moved from has to be in their own units. It was
   * built from the DESTINATION size instead, which is the same rectangle only
   * when the two decks happen to be the same size.
   *
   * 9144000 x 5143500 is the ordinary ten-inch "On-screen Show (16:9)". Its
   * RATIO is exactly 16:9, so `libraryFor` calls it an exact match and the pane
   * shows no "borrowed" line at all — the case least likely to be noticed and
   * most likely to be met.
   */
  const SMALL = { cx: 9144000, cy: 5143500 };

  async function smallDeck(): Promise<Uint8Array> {
    return makeDeck(
      [{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }, { paragraphs: [["Third"]] }],
      {},
      SMALL,
    );
  }

  async function landedShapes(
    base64: string,
    slidePath: string,
  ): Promise<{ x: number; y: number; cx: number; cy: number }> {
    const out = await Pkg.open(base64);
    const doc = await out.doc(slidePath);
    const cSld = child(doc.documentElement, P_NS, "cSld");
    const spTree = cSld ? child(cSld, P_NS, "spTree") : undefined;
    if (!spTree) throw new Error("the rebuilt slide has no shape tree");
    const union = unionOf(slideShapes(spTree));
    if (!union) throw new Error("nothing on the rebuilt slide has a frame");
    return union;
  }

  for (const id of ["confidential", "hvid-kasse-2x1-vertikale"]) {
    it(`${id}: the shapes land on the slide, not off the edge of it`, async () => {
      const report = await splice({
        deck: await smallDeck(),
        slide: 1,
        element: asSplice(element(id)),
        options: { target: "onto", group: false, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      });
      const union = await landedShapes(report.base64, report.slidePath);
      expect(union.x, "left edge").toBeGreaterThanOrEqual(0);
      expect(union.y, "top edge").toBeGreaterThanOrEqual(0);
      expect(union.x + union.cx, "right edge past the slide").toBeLessThanOrEqual(SMALL.cx);
      expect(union.y + union.cy, "bottom edge past the slide").toBeLessThanOrEqual(SMALL.cy);
    });
  }

  it("reports a landing the file actually has", async () => {
    // `SpliceReport.landed` is what the pane's card draws in grey and what the
    // footer's sentence is built from. A report that disagrees with the file is
    // the pane telling the user where the element is not.
    const report = await splice({
      deck: await smallDeck(),
      slide: 1,
      element: asSplice(element("confidential")),
      options: { target: "onto", group: false, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const union = await landedShapes(report.base64, report.slidePath);
    // Generous: the reported rectangle is the element's BOX, which for a
    // rotated stamp is its turned bounding box rather than the raw union of its
    // shapes. Being on the same part of the slide is the claim here, not being
    // identical to the EMU.
    const near = (a: number, b: number): boolean => Math.abs(a - b) < SMALL.cx * 0.1;
    expect(near(union.x, report.landed.x), `x ${union.x} vs reported ${report.landed.x}`).toBe(true);
    expect(near(union.y, report.landed.y), `y ${union.y} vs reported ${report.landed.y}`).toBe(true);
  });
});

describe("a slide whose shape tree carries an extension list of its own", () => {
  it("keeps that list last, where the schema puts it, for one shape and for several", async () => {
    // PowerPoint writes one while a slide is being co-authored.
    const pkg = await Pkg.open(await destination());
    const slide = (await pkg.slidePaths())[1] as string;
    const doc = await pkg.doc(slide);
    const cSld = child(doc.documentElement, P_NS, "cSld") as Element;
    const spTree = child(cSld, P_NS, "spTree") as Element;
    const extLst = doc.createElementNS(P_NS, "p:extLst");
    const ext = doc.createElementNS(P_NS, "p:ext");
    ext.setAttribute("uri", "{00000000-0000-0000-0000-000000000000}");
    extLst.appendChild(ext);
    spTree.appendChild(extLst);
    const deck = await pkg.toBytes();

    for (const group of [true, false]) {
      const report = await splice({
        deck,
        slide: 1,
        element: asSplice(element("hvid-kasse-2x1-vertikale")),
        options: { target: "onto", group, colours: "deck" },
        catalogue: catalogueFor(),
        store,
      });
      const tree = await treeOf(await Pkg.open(report.base64), report.slidePath);
      const names = Array.from(tree.childNodes).map((n) => (n as Element).localName);
      expect(names.at(-1), "a shape was written after the extension list").toBe("extLst");
      expect(names.filter((n) => n === "extLst")).toHaveLength(1);
      expect(report.shapes).toBe(group ? 1 : 4);
    }
  });
});

describe("a slide that carries a comment", () => {
  /**
   * A modern comment as PowerPoint for the web writes one.
   *
   * The shape matters, not just the presence: the comment part hangs off the
   * SLIDE under a Microsoft-namespaced relationship, and the slide ANCHORS it
   * from its own extension list. That anchor is why `cloneSlide` keeps the
   * relationship — its drop pass only removes what nothing names — and keeping
   * it is right for a slide being rebuilt and wrong for one being made new.
   *
   * Measured on the web on 2026-09-10 before it was written down here: a slide
   * with one comment, replaced twice and then used as the basis for a new
   * slide, came back with the comment on both.
   */
  const COMMENT_REL = "http://schemas.microsoft.com/office/2018/10/relationships/comments";
  const COMMENT_TYPE = "application/vnd.ms-powerpoint.comments+xml";

  async function deckWithComment(): Promise<Uint8Array> {
    const pkg = await Pkg.open(await destination());
    const slide = (await pkg.slidePaths())[1] as string;
    const part = "ppt/comments/modernComment_101_TEST.xml";
    pkg.setText(part, '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p188:cmLst/>');
    await pkg.addContentTypeOverride(`/${part}`, COMMENT_TYPE);
    const rId = await pkg.addRel(slide, COMMENT_REL, "../comments/modernComment_101_TEST.xml");

    // The anchor, in the slide's own extension list, naming the relationship.
    const doc = await pkg.doc(slide);
    const cSld = child(doc.documentElement, P_NS, "cSld");
    if (!cSld) throw new Error("the fixture slide has no cSld");
    const extLst = doc.createElementNS(P_NS, "p:extLst");
    const ext = doc.createElementNS(P_NS, "p:ext");
    ext.setAttribute("uri", "{575DDBBC-B0F2-4D9E-9E05-8B25F5ED30E1}");
    const anchor = doc.createElementNS("http://schemas.microsoft.com/office/powerpoint/2018/8/main", "p188:commentRel");
    anchor.setAttributeNS(R_NS, "r:id", rId);
    ext.appendChild(anchor);
    extLst.appendChild(ext);
    cSld.appendChild(extLst);
    return pkg.toBytes();
  }

  async function commentsOn(base64: string, slidePath: string): Promise<string[]> {
    const out = await Pkg.open(base64);
    return (await out.relatedParts(slidePath)).filter((p) => p.startsWith("ppt/comments/"));
  }

  it("keeps the comment when the slide is REBUILT, because it is still that slide", async () => {
    // Losing a reviewer's thread because somebody dropped a box on the slide is
    // the worst thing this add-in could quietly do.
    const report = await splice({
      deck: await deckWithComment(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(await commentsOn(report.base64, report.slidePath)).toHaveLength(1);
  });

  /**
   * A CLASSIC comment, as PowerPoint 2016 and 2019 write one — and as any deck
   * not yet upgraded to modern comments still carries.
   *
   * The difference that matters is not the part name but the ANCHOR: a modern
   * comment is named from the slide's own extension list, and a classic one is
   * named by nothing at all. It hangs off the slide under the relationship and
   * that is the whole of the link. `cloneSlide`'s drop pass removes what the
   * markup does not name, so the spelling the project already knows about in
   * `COMMENT_REL_TYPES` and in `test/probe-deck.test.ts` is exactly the one
   * that pass cannot see.
   */
  const CLASSIC_COMMENT_REL = `${R_NS}/comments`;
  const CLASSIC_COMMENT_TYPE = "application/vnd.openxmlformats-officedocument.presentationml.comments+xml";

  async function deckWithClassicComment(): Promise<Uint8Array> {
    const pkg = await Pkg.open(await destination());
    const slide = (await pkg.slidePaths())[1] as string;
    const part = "ppt/comments/comment2.xml";
    pkg.setText(part, `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<p:cmLst xmlns:p="${P_NS}"/>`);
    await pkg.addContentTypeOverride(`/${part}`, CLASSIC_COMMENT_TYPE);
    // The relationship and nothing else. No anchor: that is what makes it
    // classic, and what made it invisible to the pass that decides what stays.
    await pkg.addRel(slide, CLASSIC_COMMENT_REL, "../comments/comment2.xml");
    return pkg.toBytes();
  }

  it("keeps a CLASSIC comment when the slide is rebuilt, though nothing in the markup names it", async () => {
    // The same rule as the modern case above and the same stakes, reached by
    // the spelling the drop pass cannot see. Rebuilding the user's slide is
    // not a reason to lose their reviewer's thread, whichever PowerPoint wrote
    // it.
    const report = await splice({
      deck: await deckWithClassicComment(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(await commentsOn(report.base64, report.slidePath)).toHaveLength(1);
  });

  it("takes a classic comment away for a NEW slide, like the modern one", async () => {
    // The pair, so "keep classic comments" cannot quietly become "keep them
    // everywhere": a slide that is meant to be new must not arrive carrying
    // somebody's review thread.
    const report = await splice({
      deck: await deckWithClassicComment(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(await commentsOn(report.base64, report.slidePath)).toEqual([]);
  });

  it("takes the comment ANCHOR with the relationship, so a new slide names nothing that is gone", async () => {
    /**
     * `blank()` removes the comment RELATIONSHIP and leaves the slide's own
     * `<p188:commentRel r:id="…"/>` behind, which is the half nobody sees.
     *
     * Two things follow, and the second is worse. The anchor names a
     * relationship that is not there; and deleting a relationship FREES ITS
     * ID, so the next one this run adds — a tag part, a carried picture —
     * takes it, and the comment anchor comes out of the insert resolving to
     * somebody else's part. `clone.ts` records that exact failure as the
     * reason its own drop pass reads the markup first; `blank()` deletes
     * without reading it.
     */
    const report = await splice({
      deck: await deckWithComment(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    const doc = await out.doc(report.slidePath);
    const anchors = elements(doc, "http://schemas.microsoft.com/office/powerpoint/2018/8/main", "commentRel");
    expect(anchors, "a new slide carries no comment anchor").toHaveLength(0);
  });

  it("drops it for a NEW slide, so a review thread is not duplicated", async () => {
    const report = await splice({
      deck: await deckWithComment(),
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    expect(await commentsOn(report.base64, report.slidePath)).toEqual([]);
    // And the package is still whole: the comment part is left behind as an
    // orphan rather than deleted out from under a relationship.
    expect(problems(await partsOf(await (await Pkg.open(report.base64)).toBytes()))).toEqual([]);
  });

  it("drops the previous slide's notes for a new slide too, for the same reason", async () => {
    const deck = await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]], notes: "private note" }]);
    const report = await splice({
      deck,
      slide: 1,
      element: asSplice(element("hvid-kasse-2x1-vertikale")),
      options: { target: "new", group: true, colours: "deck" },
      catalogue: catalogueFor(),
      store,
    });
    const out = await Pkg.open(report.base64);
    expect((await out.relatedParts(report.slidePath)).filter((p) => p.startsWith("ppt/notesSlides/"))).toEqual([]);
  });
});

describe("the colour switch", () => {
  /** The rebuilt slide, serialised: what PowerPoint would draw. */
  async function slideXml(base64: string, slidePath: string): Promise<string> {
    const out = await Pkg.open(base64);
    return serializeXml(await out.doc(slidePath));
  }

  const WITH_ACCENT = "sort-streg-3-vertikale-kausalitet";

  it("leaves every scheme colour alone under This deck's theme, which is what makes the element take the deck", async () => {
    const report = await spliceOne(element(WITH_ACCENT));
    const xml = await slideXml(report.base64, report.slidePath);
    expect(xml).toContain(`<a:schemeClr val="accent1"`);
    expect(report.pinned).toBe(0);
  });

  it("pins them to the library's own values under As in the library", async () => {
    const report = await spliceOne(element(WITH_ACCENT), { colours: "library" });
    const xml = await slideXml(report.base64, report.slidePath);
    // The 16:9 library is on the stock Office palette, measured 2026-09-11:
    // accent1 is 5B9BD5 and tx1 is black, through a sysClr the theme states as
    // `windowText`.
    expect(xml).toContain(`<a:srgbClr val="5B9BD5"`);
    expect(xml).not.toContain("schemeClr");
    expect(report.pinned).toBeGreaterThan(0);
  });

  it("pins the colours inside a CARRIED part too, so a chart does not disagree with the shapes around it", async () => {
    // The library's one chart states 17 scheme colours of its own. A switch
    // that rewrote the markup and not the part it carries would leave the
    // series following the destination's theme and the frame around it not.
    const deck = element("bridging-numbers");
    const chartOf = async (base64: string): Promise<string> => {
      const out = await Pkg.open(base64);
      const path = out.partNames().find((p) => /^ppt\/charts\/chart\d+\.xml$/.test(p));
      if (!path) throw new Error("the package carries no chart");
      return out.text(path);
    };
    const following = await spliceOne(deck);
    expect(await chartOf(following.base64)).toContain("schemeClr");

    const pinnedReport = await spliceOne(deck, { colours: "library" });
    const chart = await chartOf(pinnedReport.base64);
    expect(chart).not.toContain("schemeClr");
    expect(chart).toContain(`<a:srgbClr val="5B9BD5"`);
    // And the package is still one PowerPoint would open.
    expect(problems(await partsOf(await (await Pkg.open(pinnedReport.base64)).toBytes()))).toEqual([]);
  });
});

describe("the sweep the one above leaves out", () => {
  /**
   * The shipped sweep runs every element ONE way: onto this slide, grouped,
   * this deck's theme, 16:9. Three of those four are settings a user can
   * change and the fourth is half the library, so the paths nobody swept were
   * `blank()` (a new slide), the ungrouped adopt, the 4:3 elements, and the
   * colour pin.
   *
   * Swept as a MATRIX once, in a scratch run: 212 elements × onto/new ×
   * grouped/loose, 936 packages, no finding. Kept here SAMPLED — each element
   * takes the combination its index names — because the matrix costs 51 seconds
   * and the sample costs a quarter of that while still putting every element
   * through the engine and every combination through the suite. The rotation is
   * by index rather than random: a sweep that picks differently on each run
   * reports a failure nobody can reproduce.
   */
  const COMBINATIONS = [
    { target: "onto", group: true, colours: "library" },
    { target: "new", group: true, colours: "deck" },
    { target: "new", group: false, colours: "library" },
    { target: "onto", group: false, colours: "deck" },
  ] as const;

  it("holds up as a new slide, ungrouped, with colours pinned, in both libraries", async () => {
    const deck = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [["Second"]], notes: "a note the new slide must not inherit" },
      { paragraphs: [["Third"]] },
    ]);
    const findings: string[] = [];
    for (const size of SIZES) {
      const lib = await libraryOf(size);
      for (const [i, el] of lib.catalogue.elements.entries()) {
        const options = COMBINATIONS[i % COMBINATIONS.length] as (typeof COMBINATIONS)[number];
        const what = `[${size} ${el.id} ${options.target} ${options.group ? "grouped" : "loose"} ${options.colours}]`;
        try {
          const report = await splice({
            deck,
            slide: 1,
            element: asSplice(el),
            options,
            catalogue: {
              version: "sweep",
              carried: lib.catalogue.carried,
              theme: lib.catalogue.theme,
              width: 12192000,
              height: 6858000,
            },
            store: (path) => Promise.resolve(lib.parts.get(path)),
          });
          const out = await Pkg.open(report.base64);
          const found = problems(await partsOf(await out.toBytes()));
          if (found.length) findings.push(`${what} ${found.slice(0, 2).join("; ")}`);
          const listed = await out.slidePaths();
          if (listed.length !== 1) findings.push(`${what} lists ${listed.length} slides`);
          const tagged = await readShapeTags(out, report.slidePath);
          if (!tagged.some((t) => t.element === el.id)) findings.push(`${what} carries no tag of ours`);
          // A new slide starts from the layout, so the notes of the slide it
          // was cloned from must not have come with it.
          if (options.target === "new") {
            const related = await out.relatedParts(report.slidePath);
            if (related.some((p) => p.startsWith("ppt/notesSlides/"))) findings.push(`${what} inherited the notes`);
          }
          // Pinned means pinned: nothing the library's theme can name may be
          // left as a scheme colour.
          if (options.colours === "library") {
            const xml = await out.text(report.slidePath);
            const left = [...xml.matchAll(/<a:schemeClr val="([^"]+)"/g)]
              .map((m) => m[1] ?? "")
              .filter((v) => v !== "phClr" && lib.catalogue.theme[v] !== undefined);
            if (left.length)
              findings.push(`${what} ${left.length} scheme colour(s) left: ${[...new Set(left)].join(",")}`);
          }
        } catch (e) {
          findings.push(`${what} threw ${e instanceof Error ? e.message.slice(0, 120) : String(e)}`);
        }
      }
    }
    expect(findings.slice(0, 10)).toEqual([]);
  }, 600_000);
});

describe("what the user does to the element afterwards", () => {
  /**
   * Insert, ungroup, read back, remove — every element in both libraries.
   *
   * Two defects were found by asking what a user does to a slide after an
   * insert rather than what this repo's own writer produces: grouping an
   * element with a shape of your own made it invisible to the pane, and
   * ungrouping one lost it entirely. Both were fixed against ONE element.
   *
   * The fix for the second changed what every grouped insert writes — a tag on
   * each shape inside the group — so the thing that could still be wrong is
   * element-specific: a shape kind with no `<p:nvPr>` inside a group, an id the
   * stamping collides with, a carried part the removal orphans badly. That is
   * what a sweep is for.
   *
   * The removal is the other reason. The host rounds that exercised it did so
   * with a stamp or two (`docs/DESIGN.md` section 15), and evidence from one
   * element is evidence about one element.
   */
  it("survives an ungroup and comes off again, for every element in both libraries", async () => {
    const deck = await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }]);
    // What the user's slide held before any of this. The removal has to put it
    // back to exactly that: a count that is short means a shape of theirs went,
    // and a count that is over means one of ours stayed — which is the shape
    // the ungroup used to produce, silently.
    const before = await Pkg.open(deck);
    const baseline = topLevelOf(await treeOf(before, (await before.slidePaths())[1] as string)).length;
    expect(baseline, "the fixture slide is empty, so the count below proves nothing").toBeGreaterThan(0);

    const findings: string[] = [];
    let withGroups = 0;
    let withNone = 0;

    for (const size of SIZES) {
      const lib = await libraryOf(size);
      for (const el of lib.catalogue.elements) {
        const what = `[${size} ${el.id}]`;
        try {
          const report = await splice({
            deck,
            slide: 1,
            element: asSplice(el),
            options: { target: "onto", group: true, colours: "deck" },
            catalogue: {
              version: "sweep",
              carried: lib.catalogue.carried,
              theme: lib.catalogue.theme,
              width: 12192000,
              height: 6858000,
            },
            store: (path) => Promise.resolve(lib.parts.get(path)),
          });

          // On the slide, and found there.
          const fresh = await Pkg.open(report.base64);
          if ((await slidesHolding(fresh, el.id)).length !== 1) findings.push(`${what} not found after the insert`);

          // Ungrouped, the way one keystroke does it. Whether there is a group
          // to take apart is the ELEMENT's business, not the setting's: 23 of
          // the shipped elements are a single group the owner drew, so the
          // splice wraps nothing and there is still a group on the slide.
          const pkg = await Pkg.open(report.base64);
          const freed = await ungroupTopLevel(pkg, report.slidePath);
          const after = await Pkg.open(await pkg.toBytes());
          if (freed > 0) {
            withGroups += 1;
            const tagged = (await readShapeTags(after, report.slidePath)).filter((t) => t.element === el.id);
            if (tagged.length === 0) findings.push(`${what} the ungroup lost the mark entirely`);
          } else {
            withNone += 1;
          }

          // And it still comes off, from the ungrouped slide.
          const removal = await removeElement({ deck: await after.toBytes(), slide: 0, element: el.id });
          if (removal.left !== 0) findings.push(`${what} ${removal.left} shape(s) left after the removal`);
          if (removal.removed === 0) findings.push(`${what} the removal took nothing off`);
          const out = await Pkg.open(removal.base64);
          const found = problems(await partsOf(await out.toBytes()));
          if (found.length) findings.push(`${what} ${found.slice(0, 2).join("; ")}`);
          if ((await slidesHolding(out, el.id)).length !== 0) findings.push(`${what} still listed after the removal`);
          // The slide is back to what the user had. `left` counts what still
          // carries our tag, so it answers zero for a shape that lost its mark
          // and stayed — which is precisely the defect this sweep found.
          const standing = topLevelOf(await treeOf(out, removal.slidePath)).length;
          if (standing !== baseline) findings.push(`${what} ${standing} shapes left where the user had ${baseline}`);
        } catch (e) {
          findings.push(`${what} threw ${e instanceof Error ? e.message.slice(0, 120) : String(e)}`);
        }
      }
    }

    expect(findings.slice(0, 10)).toEqual([]);
    // The vacuity guards. A sweep where nothing had a group to take apart would
    // prove nothing about the ungroup, and one where everything did would not
    // have met an element that lands as loose shapes.
    //
    // A SHARE rather than a count. It was `> 100` and read 96 the moment the
    // libraries lost ten elements each on 2026-09-16, which is the guard going
    // red for a reason that has nothing to do with what it guards. What it
    // means is "plenty of both kinds were swept", and that is a proportion:
    // 96 of 214 is the same evidence 100 of 234 was.
    const swept = withGroups + withNone;
    expect(swept, "the sweep saw no elements at all").toBeGreaterThan(50);
    expect(withGroups / swept, "nothing in either library landed with a group on the slide").toBeGreaterThan(0.3);
    expect(withNone, "every element landed with a group, so the other path went unswept").toBeGreaterThan(0);
  }, 600_000);
});
