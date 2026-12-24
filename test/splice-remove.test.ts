import { readFileSync } from "node:fs";
import JSZip from "jszip";
import { beforeAll, describe, expect, it } from "vitest";
// @ts-expect-error — plain .mjs with no types, shared with the scripts.
import { packageProblems } from "../scripts/package-integrity.mjs";
import { Pkg, harvest } from "../src/core/index.js";
import type { Catalogue, Element as CatalogueElement, Names } from "../src/core/index.js";
import { readShapeTags } from "../src/core/pptx/tags.js";
import { removeElement, slidesHolding } from "../src/core/splice/remove.js";
import { splice, type SpliceElement } from "../src/core/splice/splice.js";
import { P_NS, child } from "../src/core/pptx/xml.js";
import { makeDeck } from "./fixtures/deck.js";

/**
 * Taking an element back off a slide.
 *
 * The only thing this project does that REMOVES something from the user's own
 * deck, so the cases below are about what it leaves alone as much as what it
 * takes: a shape the user drew, a shape another add-in tagged, and the slide's
 * own layout all have to survive it.
 *
 * Every case builds its deck by actually INSERTING first, through the same
 * splice the product uses, rather than by hand-writing a tagged shape. A
 * fixture written to match the reader would agree with a remover that read the
 * wrong thing; a deck the insert produced is the deck the feature will meet.
 */

const NAMES = JSON.parse(readFileSync("template/names.en.json", "utf8")) as Names;

let library: { catalogue: Catalogue; parts: Map<string, Uint8Array | string> };

beforeAll(async () => {
  const pkg = await Pkg.open(new Uint8Array(readFileSync("template/library-16x9.pptx")));
  library = await harvest(pkg, { size: "16:9", names: NAMES });
}, 120_000);

function element(id: string): CatalogueElement {
  const found = library.catalogue.elements.find((e) => e.id === id);
  if (!found) throw new Error(`the library has no element "${id}"`);
  return found;
}

function asSplice(el: CatalogueElement): SpliceElement {
  return { id: el.id, name: el.name, kind: el.kind, box: el.box, landing: el.landing, markup: el.markup };
}

const store = (path: string): Promise<Uint8Array | string | undefined> => Promise.resolve(library.parts.get(path));

/** The user's deck after an insert of `id` onto slide `slide`, as bytes. */
async function afterInserting(id: string, slide = 1, deck?: Uint8Array): Promise<string> {
  const base =
    deck ?? (await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }, { paragraphs: [["Third"]] }]));
  const report = await splice({
    deck: base,
    slide,
    element: asSplice(element(id)),
    options: { target: "onto", group: true, colours: "deck" },
    catalogue: {
      version: "test",
      carried: library.catalogue.carried,
      theme: library.catalogue.theme,
      width: 12192000,
      height: 6858000,
    },
    store,
  });
  // The package the host would be handed lists one slide; what the USER then
  // has is that deck with the rebuild in it. For these cases the package itself
  // is the deck under test, which is what the pane hands back for the next
  // read anyway.
  return report.base64;
}

async function partsOf(bytes: Uint8Array): Promise<Map<string, string | Uint8Array>> {
  const zip = await JSZip.loadAsync(bytes);
  const parts = new Map<string, string | Uint8Array>();
  for (const [name, file] of Object.entries(zip.files)) {
    if (file.dir) continue;
    const xml = name.endsWith(".xml") || name.endsWith(".rels");
    parts.set(name, xml ? await file.async("string") : await file.async("uint8array"));
  }
  return parts;
}

describe("finding where an element is", () => {
  it("names the slides that carry it, and no others", async () => {
    const deck = await afterInserting("hvid-kasse-2x1-vertikale");
    const pkg = await Pkg.open(deck);
    // The package the splice hands back lists one slide, which is the rebuilt
    // one — so that is where the element is.
    expect(await slidesHolding(pkg, "hvid-kasse-2x1-vertikale")).toEqual([0]);
    expect(await slidesHolding(pkg, "something-else-entirely")).toEqual([]);
  });
});

describe("taking it off", () => {
  const ID = "hvid-kasse-2x1-vertikale";

  it("removes every shape the insert tagged, and says how many", async () => {
    const deck = await afterInserting(ID);
    const before = await Pkg.open(deck);
    const beforePath = (await before.slidePaths())[0] as string;
    const tagged = await readShapeTags(before, beforePath);
    expect(tagged.filter((t) => t.element === ID).length).toBeGreaterThan(0);

    const report = await removeElement({ deck, slide: 0, element: ID });
    expect(report.removed).toBe(tagged.filter((t) => t.element === ID).length);
    expect(report.left).toBe(0);

    const after = await Pkg.open(report.base64);
    expect((await readShapeTags(after, report.slidePath)).filter((t) => t.element === ID)).toEqual([]);
  });

  it("leaves the rest of the slide exactly where it was", async () => {
    // The user's own shape is the thing this feature must never touch. The
    // fixture's slide carries one, with text in it.
    const deck = await afterInserting(ID);
    const report = await removeElement({ deck, slide: 0, element: ID });
    const after = await Pkg.open(report.base64);
    const xml = await after.text(report.slidePath);
    expect(xml).toContain("Second");
  });

  it("hands back a package the integrity checker finds nothing wrong with", async () => {
    const deck = await afterInserting(ID);
    const report = await removeElement({ deck, slide: 0, element: ID });
    const bytes = await (await Pkg.open(report.base64)).toBytes();
    expect(packageProblems(await partsOf(bytes))).toEqual([]);
  });

  it("lists exactly the rebuilt slide, like every other package this add-in hands over", async () => {
    const deck = await afterInserting(ID);
    const report = await removeElement({ deck, slide: 0, element: ID });
    const after = await Pkg.open(report.base64);
    expect(await after.slidePaths()).toEqual([report.slidePath]);
  });

  it("refuses a slide that carries nothing of ours, rather than rebuilding it for nothing", async () => {
    // A rebuild that removed nothing would still be handed to the host, which
    // is an insert and a delete against somebody's deck in exchange for no
    // change at all.
    const plain = await makeDeck([{ paragraphs: [["First"]] }]);
    await expect(removeElement({ deck: plain, slide: 0, element: ID })).rejects.toThrow(/carries no/);
  });

  it("refuses a slide the deck does not have", async () => {
    const deck = await afterInserting(ID);
    await expect(removeElement({ deck, slide: 9, element: ID })).rejects.toThrow(/is not in this deck/);
  });

  it("refuses the slide one past the last, not just one well past it", async () => {
    // The bound is `>= deckSlides`, and the case that separates it from `>` is
    // the index EQUAL to the count — slide 3 of a three-slide deck. A `>` there
    // lets the index through, `paths[3]` is undefined, and the user is told
    // their slide carries nothing of ours rather than that there is no such
    // slide.
    const plain = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [["Second"]] },
      { paragraphs: [["Third"]] },
    ]);
    await expect(removeElement({ deck: plain, slide: 3, element: ID })).rejects.toThrow(
      /slide 4 is not in this deck, which has 3 slide\(s\)/,
    );
  });

  it("refuses a slide before the first one", async () => {
    // The other arm of the same check. `request.slide < 0` is one of three
    // reasons the range is refused, and an index below zero reads
    // `paths[-1]` as undefined — which looks, from further down, exactly like a
    // slide carrying nothing of ours.
    const plain = await makeDeck([{ paragraphs: [["First"]] }]);
    await expect(removeElement({ deck: plain, slide: -1, element: ID })).rejects.toThrow(
      /slide 0 is not in this deck, which has 1 slide\(s\)/,
    );
  });

  it("leaves another add-in's tagged shape alone", async () => {
    // A deck touched by think-cell carries a tagged shape on every slide it has
    // seen, and the measured deck had those tags sitting in `ppt/tags/` beside
    // ours. Keying on the tag NAME is what keeps them out of this.
    const base = await makeDeck([{ paragraphs: [["First"]], shapeTags: true }, { paragraphs: [["Second"]] }]);
    const deck = await afterInserting(ID, 0, base);
    const report = await removeElement({ deck, slide: 0, element: ID });
    const after = await Pkg.open(report.base64);
    // The vendor's own tag part is untouched, and the shape that points at it
    // is still on the slide: `readShapeTags` answers nothing for it, which is
    // exactly why the removal could not have reached it.
    expect(after.has("ppt/tags/tag9.xml")).toBe(true);
    expect(await after.text("ppt/tags/tag9.xml")).toContain("VENDOR");
    const xml = await after.text(report.slidePath);
    expect(xml).toContain("custDataLst");
  });

  it("removes one element without touching another on the same slide", async () => {
    const first = await afterInserting(ID);
    const both = await splice({
      deck: first,
      slide: 0,
      element: asSplice(element("markeringer-1")),
      options: { target: "onto", group: true, colours: "deck" },
      catalogue: {
        version: "test",
        carried: library.catalogue.carried,
        theme: library.catalogue.theme,
        width: 12192000,
        height: 6858000,
      },
      store,
    });
    const report = await removeElement({ deck: both.base64, slide: 0, element: ID });
    const after = await Pkg.open(report.base64);
    const left = await readShapeTags(after, report.slidePath);
    expect(left.filter((t) => t.element === ID)).toEqual([]);
    expect(left.filter((t) => t.element === "markeringer-1").length).toBeGreaterThan(0);
  });
});

describe("a stamp the user has since grouped with a shape of their own", () => {
  const ID = "hvid-kasse-2x1-vertikale";

  /**
   * Group the slide's tagged shape with a shape of the user's own, the way one
   * gesture in PowerPoint does, and answer the deck that comes out.
   *
   * Built by moving the tagged shape into a new `<p:grpSp>` rather than by
   * hand-writing a tagged shape inside one: what goes in the group is exactly
   * what the insert produced, which is the point of every case in this file.
   * `withTheirs` is what the user grouped it WITH — false leaves our shape
   * alone in the group, which is the deck they are left with after grouping and
   * then deleting the other shape.
   */
  async function afterGrouping(
    deck: string,
    withTheirs: boolean,
    /** An extension list on the user's group, which is what PowerPoint writes on one it is co-authoring. */
    withExtLst = false,
  ): Promise<{ base64: string; slide: number }> {
    const pkg = await Pkg.open(deck);
    const path = (await pkg.slidePaths())[0] as string;
    const tagged = (await readShapeTags(pkg, path)).filter((t) => t.element === ID);
    expect(tagged.length, "the insert tagged nothing to group").toBeGreaterThan(0);
    const ids = new Set(tagged.map((t) => t.shapeId));

    const doc = await pkg.doc(path);
    const cSld = child(doc.documentElement, P_NS, "cSld") as Element;
    const spTree = child(cSld, P_NS, "spTree") as Element;

    const group = doc.createElementNS(P_NS, "p:grpSp");
    const nvGrpSpPr = doc.createElementNS(P_NS, "p:nvGrpSpPr");
    const cNvPr = doc.createElementNS(P_NS, "p:cNvPr");
    cNvPr.setAttribute("id", "900");
    cNvPr.setAttribute("name", "Brugerens gruppe");
    nvGrpSpPr.appendChild(cNvPr);
    nvGrpSpPr.appendChild(doc.createElementNS(P_NS, "p:cNvGrpSpPr"));
    nvGrpSpPr.appendChild(doc.createElementNS(P_NS, "p:nvPr"));
    group.appendChild(nvGrpSpPr);
    group.appendChild(doc.createElementNS(P_NS, "p:grpSpPr"));

    if (withTheirs) {
      const own = doc.createElementNS(P_NS, "p:sp");
      const nvSpPr = doc.createElementNS(P_NS, "p:nvSpPr");
      const ownId = doc.createElementNS(P_NS, "p:cNvPr");
      ownId.setAttribute("id", "901");
      ownId.setAttribute("name", "Min egen kasse");
      nvSpPr.appendChild(ownId);
      nvSpPr.appendChild(doc.createElementNS(P_NS, "p:cNvSpPr"));
      nvSpPr.appendChild(doc.createElementNS(P_NS, "p:nvPr"));
      own.appendChild(nvSpPr);
      own.appendChild(doc.createElementNS(P_NS, "p:spPr"));
      group.appendChild(own);
    }

    let anchored = false;
    for (const node of Array.from(spTree.childNodes)) {
      if (node.nodeType !== 1) continue;
      const shape = node as Element;
      const first = Array.from(shape.childNodes).find((n) => n.nodeType === 1) as Element | undefined;
      const id = first ? child(first, P_NS, "cNvPr")?.getAttribute("id") : undefined;
      if (id === null || id === undefined || !ids.has(id)) continue;
      if (!anchored) {
        spTree.insertBefore(group, shape);
        anchored = true;
      }
      group.appendChild(shape);
    }
    expect(anchored, "no tagged shape was found to move into the group").toBe(true);
    if (withExtLst) {
      // LAST, which is where CT_GroupShape puts it and where PowerPoint writes
      // it. The uri is the one PowerPoint uses for a group's own extension.
      const extLst = doc.createElementNS(P_NS, "p:extLst");
      const ext = doc.createElementNS(P_NS, "p:ext");
      ext.setAttribute("uri", "{FAA26D3D-D897-4be2-8F04-BA451C77F1D7}");
      extLst.appendChild(ext);
      group.appendChild(extLst);
    }
    return { base64: await pkg.toBase64(), slide: 0 };
  }

  it("is still listed as used, because it is still on the slide", async () => {
    const grouped = await afterGrouping(await afterInserting(ID), true);
    const pkg = await Pkg.open(grouped.base64);
    expect(await slidesHolding(pkg, ID)).toEqual([0]);
  });

  it("comes off, and the shape the user drew stays where it was", async () => {
    const grouped = await afterGrouping(await afterInserting(ID), true);
    const report = await removeElement({ deck: grouped.base64, slide: grouped.slide, element: ID });
    expect(report.removed).toBeGreaterThan(0);
    expect(report.left).toBe(0);

    const after = await Pkg.open(report.base64);
    const xml = await after.text(report.slidePath);
    expect(xml, "the user's own shape went with it").toContain("Min egen kasse");
    expect(xml, "the group the user made was taken apart").toContain("Brugerens gruppe");
    expect(await slidesHolding(after, ID)).toEqual([]);
    expect(packageProblems(await partsOf(await after.toBytes()))).toEqual([]);
  });

  it("takes the user's group with it when the removal is what emptied it", async () => {
    // A group with nothing in it is not something PowerPoint writes, and the
    // schema does not allow it either. The user is left with the slide they
    // would have had if the stamp had never been grouped.
    const grouped = await afterGrouping(await afterInserting(ID), false);
    const report = await removeElement({ deck: grouped.base64, slide: grouped.slide, element: ID });
    const after = await Pkg.open(report.base64);
    const xml = await after.text(report.slidePath);
    expect(xml, "an empty group was left on the slide").not.toContain("Brugerens gruppe");
    expect(await slidesHolding(after, ID)).toEqual([]);
    expect(packageProblems(await partsOf(await after.toBytes()))).toEqual([]);
  });

  it("takes it even when the group carries an extension list of its own", async () => {
    // The case above, with the one thing PowerPoint adds to a group it is
    // CO-AUTHORING. `slideShapes` excluded `<p:nvGrpSpPr>` and `<p:grpSpPr>`
    // and not `<p:extLst>`, so a group whose only remaining child was its own
    // extension list answered "one shape" and read as still occupied — and the
    // empty `<p:grpSp>` above stayed on the user's slide. The route is a user's
    // deck rather than anything this add-in writes: neither library deck nor
    // the validators deck carries a shape-level extension list, which is why
    // the case above could not see it.
    const grouped = await afterGrouping(await afterInserting(ID), false, true);
    const report = await removeElement({ deck: grouped.base64, slide: grouped.slide, element: ID });
    const after = await Pkg.open(report.base64);
    const xml = await after.text(report.slidePath);
    expect(xml, "an empty group was left on the slide").not.toContain("Brugerens gruppe");
    expect(await slidesHolding(after, ID)).toEqual([]);
    expect(packageProblems(await partsOf(await after.toBytes()))).toEqual([]);
  });

  it("lets go of a line the user drew to the element, and only at that end", async () => {
    // The number is free once the box is gone and the next insert may take it,
    // so a line still naming it comes back glued to a stranger.
    const pkg = await Pkg.open(await afterInserting(ID));
    const path = (await pkg.slidePaths())[0] as string;
    const ours = (await readShapeTags(pkg, path))[0]?.shapeId ?? "";
    expect(ours).not.toBe("");
    const line = (id: number, from: string, to: string): string =>
      `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="${id}" name="Min streg"/><p:cNvCxnSpPr>` +
      `<a:stCxn id="${from}" idx="0"/><a:endCxn id="${to}" idx="1"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>`;
    const box =
      `<p:sp><p:nvSpPr><p:cNvPr id="901" name="Min egen kasse"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>` +
      line(902, ours, "901");
    const xml = await pkg.text(path);
    pkg.setText(path, xml.replace("</p:spTree>", `${box}</p:spTree>`));

    const report = await removeElement({ deck: await pkg.toBase64(), slide: 0, element: ID });
    const after = await (await Pkg.open(report.base64)).text(report.slidePath);
    expect(after, "the line itself went").toContain("Min streg");
    expect(after, "still glued to the box that is gone").not.toContain("stCxn");
    expect(after, "the end on the user's own box came loose").toMatch(/endCxn id="901"/);
  });

  it("keeps a line on a shape that states the same id as the element", async () => {
    const pkg = await Pkg.open(await afterInserting(ID));
    const path = (await pkg.slidePaths())[0] as string;
    const ours = (await readShapeTags(pkg, path))[0]?.shapeId ?? "";
    const theirs =
      `<p:sp><p:nvSpPr><p:cNvPr id="${ours}" name="Min egen kasse"/><p:cNvSpPr/><p:nvPr/></p:nvSpPr><p:spPr/></p:sp>` +
      `<p:cxnSp><p:nvCxnSpPr><p:cNvPr id="902" name="Min streg"/><p:cNvCxnSpPr><a:stCxn id="${ours}" idx="0"/>` +
      `</p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr><p:spPr/></p:cxnSp>`;
    const xml = await pkg.text(path);
    pkg.setText(path, xml.replace("</p:spTree>", `${theirs}</p:spTree>`));

    const report = await removeElement({ deck: await pkg.toBase64(), slide: 0, element: ID });
    const after = await (await Pkg.open(report.base64)).text(report.slidePath);
    expect(after).toContain(`<a:stCxn id="${ours}"`);
  });

  it("leaves the user's own shape that states the SAME id as the element", async () => {
    // PowerPoint opens a slide holding one id twice, and other generators write
    // them. The id is not the shape: the tag is on ours and not on theirs.
    const pkg = await Pkg.open(await afterInserting(ID));
    const path = (await pkg.slidePaths())[0] as string;
    const tagged = await readShapeTags(pkg, path);
    const doc = await pkg.doc(path);
    const cSld = child(doc.documentElement, P_NS, "cSld") as Element;
    const spTree = child(cSld, P_NS, "spTree") as Element;
    const own = doc.createElementNS(P_NS, "p:sp");
    const nvSpPr = doc.createElementNS(P_NS, "p:nvSpPr");
    const cNvPr = doc.createElementNS(P_NS, "p:cNvPr");
    cNvPr.setAttribute("id", tagged[0]?.shapeId ?? "");
    cNvPr.setAttribute("name", "Min egen kasse");
    nvSpPr.appendChild(cNvPr);
    nvSpPr.appendChild(doc.createElementNS(P_NS, "p:cNvSpPr"));
    nvSpPr.appendChild(doc.createElementNS(P_NS, "p:nvPr"));
    own.appendChild(nvSpPr);
    own.appendChild(doc.createElementNS(P_NS, "p:spPr"));
    // And a group of theirs that was empty before anybody asked for anything.
    const empty = doc.createElementNS(P_NS, "p:grpSp");
    const nvGrpSpPr = doc.createElementNS(P_NS, "p:nvGrpSpPr");
    const groupId = doc.createElementNS(P_NS, "p:cNvPr");
    groupId.setAttribute("id", "950");
    groupId.setAttribute("name", "Tom gruppe");
    nvGrpSpPr.appendChild(groupId);
    empty.appendChild(nvGrpSpPr);
    empty.appendChild(doc.createElementNS(P_NS, "p:grpSpPr"));
    spTree.appendChild(own);
    spTree.appendChild(empty);

    const report = await removeElement({ deck: await pkg.toBase64(), slide: 0, element: ID });
    expect(report.removed).toBe(tagged.length);
    const xml = await (await Pkg.open(report.base64)).text(report.slidePath);
    expect(xml, "the user's own shape went with it").toContain("Min egen kasse");
    expect(xml, "a group this removal did not empty went with it").toContain("Tom gruppe");
  });

  it("keeps a group the extension list is not the only thing left in", async () => {
    // The pair: "ignore the extension list when counting" must not become
    // "remove a group that still holds the user's own shape".
    const grouped = await afterGrouping(await afterInserting(ID), true, true);
    const report = await removeElement({ deck: grouped.base64, slide: grouped.slide, element: ID });
    const after = await Pkg.open(report.base64);
    const xml = await after.text(report.slidePath);
    expect(xml, "the user's own shape went with it").toContain("Min egen kasse");
    expect(xml, "the group the user made was taken apart").toContain("Brugerens gruppe");
    expect(packageProblems(await partsOf(await after.toBytes()))).toEqual([]);
  });
});
