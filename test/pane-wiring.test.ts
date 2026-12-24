/**
 * @vitest-environment jsdom
 */
import { readFileSync } from "node:fs";
import { afterEach, describe, expect, it, vi } from "vitest";
import { Pkg } from "../src/core/pptx/pkg.js";
import { TAG_CATALOGUE, TAG_ELEMENT, writeShapeTags } from "../src/core/pptx/tags.js";
import { makeDeck } from "./fixtures/deck.js";

/**
 * The pane's entry point, wired.
 *
 * `pane-render.test.ts` calls `render` directly, so `main.ts` — the only file
 * in `src/pane` that touches Office.js, the other being `src/office/powerpoint.ts`,
 * which `office-host.test.ts` covers — would otherwise run nowhere in the suite. It runs
 * here with `Office` stubbed to the ONE thing it reads — `onReady` — and with
 * the host calls and the catalogue fetch mocked, because neither a PowerPoint
 * nor a site to fetch from exists in a test runner. The theme colour used to be
 * read off `Office.context` here too; it moved behind `themeBackground` on
 * 2026-09-12, so the stub below answers it and the global carries only
 * `onReady`. Nothing in `main.ts` touching `Office.context` is exactly the
 * claim that keeps this stub small.
 *
 * What this file is for is the WIRING, not the decisions: that the pane boots,
 * that it stops with a sentence on a host below the floor, that the live region
 * is made once and outside the pane, and that a library which does not arrive
 * ends as a screen with a retry on it rather than a blank one.
 */
type Readiness = { ok: boolean; detail: string };
let readiness: Readiness = { ok: true, detail: "fine" };
type IndexMode = "fail" | "ok" | "hang";
let indexMode: IndexMode = "fail";
/**
 * Whether the index carries a 4:3 library as well, and in the OTHER order.
 *
 * Off by default, so every case written before it sees the index it always saw.
 * The case that turns it on is about the pane choosing its first open category
 * against the library that matches the deck rather than the 16:9 one it starts
 * from, and the two libraries have to disagree about which category comes first
 * for that choice to be visible at all. The real libraries agree today, which is
 * luck rather than a rule, so the disagreement is made here on purpose.
 */
let bothSizes = false;
/** What PowerPoint answers for its own chrome colour, per case. */
let themeColour: string | undefined;

vi.mock("../src/office/powerpoint.js", () => ({
  ready: () => readiness,
  hostSupports: () => host.supports15,
  // The one selection write, recorded; the read-back answers what the case set.
  selectSlide: (id: string) => {
    host.selected.push(id);
    return Promise.resolve(host.selectAnswers ?? { supported: true, selected: [id] });
  },
  // Every call the pane can make, so a missing export cannot be mistaken for a
  // pane that decided not to make it. The last case in this file holds this
  // list against the real module, because the claim above was untrue for three
  // exports before anyone noticed.
  // The deck's size as the pane's own inserts and deletes have left it. It
  // stood still until 2026-09-24, so an Undo read the same count whatever the
  // insert had done — and the undo's check against the count its insert left
  // could not be driven for "as a new slide", the one target it matters most for.
  slideCount: () => Promise.resolve(host.slides + host.grown),
  // The count the pane is waiting for, unless this run is refusing.
  countReaching: (want: number) => {
    host.countCalls += 1;
    // A count read that RAISES, which is not the same as one that disagrees.
    // `withTimeout` rejects on the budget and on any host raise alike, and
    // `timeout.ts` records this host taking 40 s for a 40 KB read on a session
    // that had been through a timeout reload — so this is the ordinary way the
    // read after a landed insert fails, not an exotic one.
    if (host.countRaises) return Promise.reject(new Error("gave up waiting for counting the deck's slides"));
    // One NAMED read that does not reach what it was asked for, counted from
    // one. `refuseAt` beside it keys off `cycles`, which only the insert
    // moves, so it cannot single out the SECOND read of one insert — and the
    // second read is the removal's, which is the one a case about a removal
    // that did not land has to miss.
    if (host.missCountAt === host.countCalls) return Promise.resolve(host.slides + 1);
    return Promise.resolve(host.cycles === host.refuseAt ? host.slides : want);
  },
  readDeck: () => {
    // Only the FIRST call waits, and the field is cleared synchronously so the
    // second caller does not join the queue. That is what lets a case hold the
    // deck read that "Used in this deck" starts with while an insert — whose
    // own read is the second call — runs all the way through underneath it.
    const hold = host.holdRead;
    host.holdRead = undefined;
    const during = host.duringRead;
    host.duringRead = undefined;
    during?.();
    if (deckBase64 === undefined) return Promise.reject(new Error("no deck in a test runner"));
    const answer = { base64: deckBase64, bytes: 1, ms: 1 };
    host.onNextListing = host.afterRead;
    host.afterRead = undefined;
    return hold ? hold.then(() => answer) : Promise.resolve(answer);
  },
  currentSlide: () => Promise.resolve(host.current),
  selectedShape: () => Promise.resolve(undefined),
  selectedSlides: () => Promise.resolve(host.selectedSlides),
  slideIdAt: (index: number) => {
    host.slideIdCalls += 1;
    if (!host.namesSlides) return Promise.resolve(undefined);
    // A case can script one read to answer a DIFFERENT id, which is a slide
    // dragged into that slot while the run was in flight.
    const swapped = host.slideIdSwapFrom > 0 && host.slideIdCalls >= host.slideIdSwapFrom;
    if (swapped) return Promise.resolve("999");
    return Promise.resolve(deckIds()[index]);
  },
  /**
   * The deck's ids IN ORDER, which is what a run of cycles now aims with.
   *
   * This harness used to answer "256" to every `slideIdAt` whatever the index,
   * which was enough while the runs walked positions and only ever compared one
   * id with itself. It is not enough to model a REORDER: following a slide
   * needs the deck to have an order to follow it through.
   *
   * So the fake deck is a list, `host.ids`, and a case can drag a slide with
   * `moveSlide` or take one out with `dropSlide` — including from inside a
   * cycle, which is the window the whole guard exists for.
   */
  // `listsIds` is separate from `namesSlides` on purpose: a listing that does
  // not answer is its own case for the undo's creation-id check, and turning
  // `namesSlides` off would also stop `slideIdAt`, which the undo needs to aim
  // the restored original — so the case would fail somewhere else first.
  slideIds: () => {
    const listed = host.namesSlides && host.listsIds ? [...deckIds()] : undefined;
    // AFTER this answer is taken: the drag the listing just missed.
    const then = host.onNextListing;
    host.onNextListing = undefined;
    then?.();
    return Promise.resolve(listed);
  },
  onSlideChange: () => {
    host.followed += 1;
    return Promise.resolve(false);
  },
  insertPackage: () => {
    host.cycles += 1;
    // Not when this cycle is the one `refuseAt` says did not land, or the fake
    // deck would be a slide bigger than the pane's own confirmed reads.
    if (host.cycles !== host.refuseAt) host.grown += 1;
    // INSIDE the cycle, between the insert and the delete — the window the
    // whole guard exists for, and the only place a case can reach it.
    host.duringInsert?.();
    // The notice AS IT STANDS at each cycle's insert, so a case can see whether
    // a run of several says where it has got to or freezes on one sentence.
    host.noticesSeen.push(document.querySelector(".notice")?.textContent ?? "");
    return Promise.resolve(undefined);
  },
  removeSlideAt: (at: number) => {
    host.removed.push(at);
    // Refusing ONE delete of a run, rather than all of them. A case about the
    // second cycle stranding needs the first to succeed, or there is nothing
    // for "Removed from 1 of 2 slides" to count.
    if (host.refuseRemovalAt === host.removed.length) {
      return Promise.resolve("the host refused");
    }
    if (!host.refuseRemoval) {
      host.grown -= 1;
      // Whatever now sits at that index is a DIFFERENT slide from the one just
      // deleted: after an "onto this slide" insert it is the rebuilt copy, which
      // has an id of its own. Until 2026-09-24 the fake kept the deleted slide's
      // id there, which is a deck no host can produce — and the undo now tells
      // an already-reverted insert apart by exactly that id.
      //
      // It is also what lets a case say "my delete LANDED": the deleted id is
      // gone from the list, which is the one thing separating a stranded copy
      // from a count that disagrees because the user changed the deck.
      // `refuseRemoval` is then the fake saying the delete really failed.
      const ids = [...deckIds()];
      if (at < ids.length) ids[at] = `r${host.removed.length}`;
      host.ids = ids;
      // And the user, who was on the deleted slide, is on the one that took its
      // place. A selection naming a slide the listing has not got is a deck no
      // host can produce either.
      const next = ids[at];
      if (host.current?.index === at && next !== undefined) host.current = { index: at, id: next };
    }
    return Promise.resolve(host.refuseRemoval ? "the host refused" : undefined);
  },
  hostStamp: () => ({ host: "PowerPoint", platform: "PC" }),
  deckUrl: () => host.url,
  themeBackground: () => themeColour,
  openExternal: (url: string) => {
    opened.push(url);
    return externalOpens;
  },
}));

/**
 * The splice, stubbed to record what it was asked for.
 *
 * The engine is tested against real decks elsewhere; what this file needs is
 * the one thing only the wiring knows — which insert TARGET the pane passed for
 * a given click. The stub answers a report, and the pane then stops of its own
 * accord because `currentSlide` names no slide, which is a path this file
 * already covers.
 */
/**
 * Ticks `waitFor` may spend before it gives up, at 5 ms each.
 *
 * It waits on REAL work — opening a package, splicing an element — and the
 * budget was 200 ticks, one second. On a loaded CI runner that is not
 * enough: the wait fell through, the case carried on before the insert had
 * landed, and the failure surfaced as `expected +0 to be 1` in an assertion
 * about something else entirely. It went red on two separate pull requests,
 * once on a re-run of the same commit, always on
 * "a deck read that the deck outran" — the slowest of them, because it holds
 * a read open while the insert runs underneath.
 *
 * Thirty seconds is far past any honest run here (the slowest takes about a
 * second) and still bounded, so a genuinely stuck wait fails rather than
 * hanging the suite.
 */
const WAIT_TICKS = 6000;

/**
 * Wait for the pane to finish something, and SAY SO when it does not.
 *
 * Every wait in this file used to be its own loop, and every one of them fell
 * through silently: the budget ran out, the case carried on, and whatever
 * assertion came next reported the timeout as its own failure. One of them was
 * worse than that — it returned `""` on timeout, so a wait that never finished
 * arrived at the assertion as `expected '' to contain ...`, which reads as the
 * pane having said the wrong thing rather than the pane never having spoken.
 *
 * A guard that goes red for the wrong reason is worse than no guard, so this
 * one names what it was waiting for and how long it waited. The budget stays
 * `WAIT_TICKS` for every caller: the loops that carried a shorter one were the
 * likeliest to flake on a loaded runner, and nothing here is waiting on work
 * that should take a second.
 */
async function waitFor(what: string, done: () => unknown, ticks = WAIT_TICKS): Promise<void> {
  for (let i = 0; i < ticks; i++) {
    if (done()) return;
    await new Promise((resolve) => setTimeout(resolve, 5));
  }
  throw new Error(`waited ${(ticks * 5) / 1000}s for ${what}, and it never happened`);
}
const spliced: { target: string; slide: number; notice: string; group: boolean }[] = [];
/** Every store fetch, with the library size the store answering it was built for. */
const storeFetches: { size: string; what: string }[] = [];
vi.mock("../src/core/splice/splice.js", () => ({
  splice: async (request: {
    slide: number;
    options: { target: string; group: boolean };
    store: (path: string) => Promise<unknown>;
  }) => {
    // The notice AS IT STANDS when this cycle starts, so a case can see whether
    // a run of several says where it has got to or freezes on one sentence.
    spliced.push({
      target: request.options.target,
      group: request.options.group,
      slide: request.slide,
      notice: document.querySelector(".notice")?.textContent ?? "",
    });
    // The real splice fetches every carried part through this closure, from
    // inside `carry`, several awaits deep. The hold lets a case put that fetch
    // AFTER something else has happened — which is the whole race here.
    if (host.spliceHold) {
      const hold = host.spliceHold;
      host.spliceHold = undefined;
      await hold;
    }
    await request.store("ppt/media/image10.emf");
    return Promise.resolve({
      base64: "",
      deckSlides: 3,
      slidePath: "ppt/slides/slide1.xml",
      landed: { x: 0, y: 0, cx: 1, cy: 1 },
      shapes: 1,
      grouped: false,
      parts: 0,
      placeholders: 0,
      pinned: 0,
      held: host.held,
      ...(host.creationId === undefined ? {} : { creationId: host.creationId }),
    });
  },
  onlySlide: () => Promise.resolve({ base64: "", path: "ppt/slides/slide1.xml" }),
}));

/** Every URL the pane asked the host to open, and whether the host obliged. */
const opened: string[] = [];
let externalOpens = true;
/** The deck `readDeck` hands back, when a case has built one. */
let deckBase64: string | undefined;

/**
 * A host that can be made to refuse.
 *
 * `cycles` counts insert-then-remove rounds, which is what "Remove from N
 * slides" does one of per slide; `refuseAt` is the 1-based cycle whose count
 * will NOT agree, which is the failure the run has to stop on rather than press
 * through. Zero refuses nothing.
 */
/**
 * The fake deck's ids, in order.
 *
 * Derived from the slide COUNT unless a case has set them, so every existing
 * case gets a sensible deck (`s0`, `s1`, …) without saying so, and a case about
 * reordering can take control. `256` stays the id of the first slide because a
 * dozen cases quote it.
 */
function deckIds(): string[] {
  if (host.ids) return host.ids;
  // At least as long as the selection reaches. Several cases select slide 8 of
  // a deck whose `slides` count they never set, which was invisible while
  // `slideIdAt` answered the same id whatever the index — and becomes "that
  // slide does not exist" the moment the run aims by id.
  const furthest = (host.selectedSlides ?? []).reduce((a, b) => Math.max(a, b), -1);
  const current = host.current?.index ?? -1;
  const length = Math.max(host.slides, furthest + 1, current + 1, 0);
  const ids = Array.from({ length }, (_, i) => `s${i}`);
  // The slide the case says the user is ON keeps the id the case gave it. Half
  // a dozen cases set `current` to `{ index: 1, id: "256" }`, and a deck that
  // put "256" at index 0 would tell the insert its slide had been dragged away
  // — a harness disagreeing with itself, reported as the product refusing.
  //
  // And ONLY there: "256" at index 0 as well would make the id ambiguous, and
  // `indexOfSlide` answers the first match, so every removal aimed at index 0.
  // A fake deck with two slides claiming one id is not a deck.
  if (host.current && host.current.index >= 0 && host.current.index < ids.length) {
    ids[host.current.index] = host.current.id;
  } else if (ids.length > 0) {
    // The id a dozen cases quote for the first slide, when nothing else claims it.
    ids[0] = "256";
  }
  return ids;
}

/** Drag a slide in the strip, the way a user can while a run is in flight. */
function moveSlide(from: number, to: number): void {
  const ids = [...deckIds()];
  const [moved] = ids.splice(from, 1);
  if (moved !== undefined) ids.splice(to, 0, moved);
  host.ids = ids;
}

/**
 * The deck's ids as a host that MARKS them answers, with one slide carrying
 * the creation id the stubbed splice wrote.
 *
 * `deckIds` answers `s0`, `s1`, … with no `#suffix`, which is a host that
 * marks nothing — the shape Mac and iPad are assumed to have, and the one
 * `undoAim` falls back on. Both hosts this repository has measured DO mark
 * them (probe question 8, 2026-09-24), so a case about the creation-id check
 * has to say so.
 *
 * The prefixes start at 300 and never include `256`, which is deliberate:
 * `256` is the id the undo cases give the USER's own slide, and `sameSlideId`
 * treats a bare `256` as matching `256#anything` (office-js#2474). A rebuilt
 * slide handed prefix `256` would therefore trip `undoAlreadyReverted` and the
 * case would pass for the wrong reason.
 */
function markIds(deck: number, rebuiltAt: number): void {
  host.ids = Array.from({ length: deck }, (_, i) => `${300 + i}#${i === rebuiltAt ? host.creationId : 9000 + i}`);
}

/** Take a slide out of the deck entirely, which is the case a run must NOT delete into. */
function dropSlide(at: number): void {
  const ids = [...deckIds()];
  ids.splice(at, 1);
  host.ids = ids;
}

const host = {
  slides: 3,
  /** How far the pane's own inserts and deletes have moved the count from `slides`. */
  grown: 0,
  cycles: 0,
  refuseAt: 0,
  namesSlides: true,
  /** Whether `slideIds` answers at all. See the stub for why it is not `namesSlides`. */
  listsIds: true,
  supports15: true,
  /** Every id the pane asked the host to select. */
  selected: [] as string[],
  /** What `selectSlide` answers, when a case wants something other than the slide asked for. */
  selectAnswers: undefined as { supported: boolean; selected: string[] | null; error?: string } | undefined,
  /**
   * The slide the user is on, and it is UNDEFINED by default on purpose.
   *
   * Most cases in this file want the insert to stop early — the pane refuses
   * when the host will not name the slide, which is one line after the splice
   * and is what keeps them from needing a whole deck. A case that wants a
   * finished insert sets this.
   */
  current: undefined as { index: number; id: string } | undefined,
  /**
   * The creation id the stubbed splice reports writing into the rebuilt slide.
   *
   * Set by default, because the undo now reads the deck's listing whenever the
   * entry carries one — so leaving it undefined would make every case in this
   * file skip that read and hide the cost of it. The default deck's ids carry
   * no `#suffix`, so `undoAim` answers "this host marks nothing" and the undo
   * behaves exactly as it did before the check existed; a case that wants the
   * check to DECIDE calls `markIds`.
   */
  creationId: 4242 as number | undefined,
  /** What the stubbed splice reports the destination slide already held. */
  held: 0,
  /** Set to hold the next `readDeck` open, so something else can finish under it. */
  holdRead: undefined as Promise<void> | undefined,
  /** Run while the next deck read is in flight, once: the user dragging a slide under it. */
  duringRead: undefined as (() => void) | undefined,
  /** Run once, just after the listing that follows the next deck read: a drag that comes later still. */
  afterRead: undefined as (() => void) | undefined,
  onNextListing: undefined as (() => void) | undefined,
  /** Set to hold the splice open just before it fetches a carried part. */
  spliceHold: undefined as Promise<void> | undefined,
  /** Every position the pane asked the host to delete, in order. */
  removed: [] as number[],
  /** True when `removeSlideAt` should refuse, which is how an undo is made to fail. */
  refuseRemoval: false,
  /** Which single `removeSlideAt` call refuses, counted from one. Zero refuses none. */
  refuseRemovalAt: 0,
  /** Whether the confirming count read raises rather than answering. */
  countRaises: false,
  /** How many times `countReaching` has been asked this case. */
  countCalls: 0,
  /** Which of those reads answers the deck's grown size instead of the one asked for. */
  missCountAt: 0,
  /** The URL the host gives for the open deck; undefined is an unsaved one. */
  url: undefined as string | undefined,
  /** How many times the pane asked to be told about a slide change. */
  followed: 0,
  /** What `selectedSlides` answers: every selected slide, counting from zero. */
  selectedSlides: undefined as number[] | undefined,
  /** How many times `slideIdAt` has been asked this case. */
  slideIdCalls: 0,
  /** From which read on the answer is a DIFFERENT id — a slide dragged into the slot. */
  slideIdSwapFrom: 0,
  /**
   * The fake deck's slide ids, in order. Undefined means "derive from `slides`",
   * which is what almost every case wants; a case that reorders sets it.
   */
  ids: undefined as string[] | undefined,
  /** Run inside a cycle, between the insert and the delete: a user dragging a thumbnail. */
  duringInsert: undefined as (() => void) | undefined,
  /** The notice on screen at each cycle's insert, in order. */
  noticesSeen: [] as string[],
};

vi.mock("../src/pane/catalogue.js", async () => {
  const actual = await vi.importActual<typeof import("../src/pane/catalogue.js")>("../src/pane/catalogue.js");
  return {
    ...actual,
    // The real store fetches an element's markup from the site, and there is no
    // site here. Everything it would have fetched is empty: what these cases
    // are about is which options the pane hands the splice, not what it splices.
    // Records the SIZE it was built with and answers it, so a case can see
    // which library's directory a fetch would have gone to. `load` replaces the
    // module-level store when the deck turns out to be the other shape, and the
    // question is whether an insert already in flight follows it.
    Store: class {
      size: string;
      constructor(size: string) {
        this.size = size;
      }
      markup(): Promise<{ xml: string; rels: []; parts: [] }> {
        storeFetches.push({ size: this.size, what: "markup" });
        return Promise.resolve({ xml: "", rels: [], parts: [] });
      }
      part(): Promise<undefined> {
        storeFetches.push({ size: this.size, what: "part" });
        return Promise.resolve(undefined);
      }
    },
    loadIndex: () =>
      indexMode === "hang"
        ? new Promise(() => undefined)
        : indexMode === "fail"
          ? Promise.reject(new Error("the site did not answer"))
          : Promise.resolve({
              version: "v1",
              sizes: {
                "16:9": {
                  size: "16:9",
                  width: 12192000,
                  height: 6858000,
                  categories: [
                    { key: "boxes", name: "White boxes" },
                    { key: "stamps", name: "Stamps and labels" },
                  ],
                  elements: [
                    {
                      id: "one-box",
                      key: "En kasse",
                      name: "One box",
                      category: { key: "boxes", name: "White boxes" },
                      slide: 1,
                      kind: "slide",
                      box: { x: 0.1, y: 0.2, w: 0.5, h: 0.5 },
                      landing: "layout",
                      shapes: 1,
                      tags: ["boxes"],
                      markup: { xml: "", rels: [], parts: [] },
                    },
                    // A PART, which is what "Remove from N slides" is offered
                    // on, and the one the removal cases insert for real.
                    {
                      id: "markeringer-1",
                      key: "Markeringer 1",
                      name: "Marker, circle",
                      category: { key: "stamps", name: "Stamps and labels" },
                      slide: 2,
                      kind: "part",
                      box: { x: 0.6, y: 0.1, w: 0.2, h: 0.2 },
                      landing: "cursor",
                      shapes: 1,
                      tags: ["stamp"],
                      markup: { xml: "", rels: [], parts: [] },
                    },
                  ],
                  carried: {},
                },
                ...(bothSizes
                  ? {
                      "4:3": {
                        size: "4:3",
                        width: 9144000,
                        height: 6858000,
                        // The other order, which is the whole point of this
                        // library: the first category here is the SECOND one
                        // over in 16:9.
                        categories: [
                          { key: "stamps", name: "Stamps and labels" },
                          { key: "boxes", name: "White boxes" },
                        ],
                        elements: [
                          {
                            id: "markeringer-1",
                            key: "Markeringer 1",
                            name: "Marker, circle",
                            category: { key: "stamps", name: "Stamps and labels" },
                            slide: 1,
                            kind: "part",
                            box: { x: 0.6, y: 0.1, w: 0.2, h: 0.2 },
                            landing: "cursor",
                            shapes: 1,
                            tags: ["stamp"],
                            markup: { xml: "", rels: [], parts: [] },
                          },
                          {
                            id: "one-box",
                            key: "En kasse",
                            name: "One box",
                            category: { key: "boxes", name: "White boxes" },
                            slide: 2,
                            kind: "slide",
                            box: { x: 0.1, y: 0.2, w: 0.5, h: 0.5 },
                            landing: "layout",
                            shapes: 1,
                            tags: ["boxes"],
                            markup: { xml: "", rels: [], parts: [] },
                          },
                        ],
                        carried: {},
                      },
                    }
                  : {}),
              },
            }),
  };
});

async function openPane(theme?: string): Promise<HTMLElement> {
  document.body.innerHTML = '<header><b>SSF</b><span>Slide Elements</span></header><div id="pane"></div>';
  themeColour = theme;
  // `onReady` and nothing else. A `context` here would let a read of it slip
  // back into `main.ts` unnoticed, and every host read belongs behind the stub.
  const office = {
    onReady: (cb: () => void) => {
      cb();
      return Promise.resolve();
    },
  };
  vi.stubGlobal("Office", office);
  vi.resetModules();
  await import("../src/pane/main.js");
  return document.getElementById("pane") as HTMLElement;
}

/** Let the loading chain settle: `Office.onReady` starts it and does not await it. */
const settle = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 0));

/**
 * Put the first category's tiles on screen.
 *
 * It presses the heading only when the heading says the category is SHUT.
 * Since 2026-09-16 the pane opens the top category on a deck it has never seen,
 * and every test here boots with empty storage — so the unconditional click
 * these tests used to do now CLOSES the very tiles the test is about. Ten of
 * them went red at once, which is the change being noticed properly rather than
 * a fault.
 *
 * Asking the button what state it is in keeps each test about its own subject
 * instead of about whatever the default happens to be this month.
 */
function showFirstCategory(pane: HTMLElement): void {
  const head = pane.querySelector<HTMLElement>('[data-action="category"]');
  if (head?.getAttribute("aria-expanded") === "false") head.click();
}

/**
 * Wait until the pane is not in the middle of anything.
 *
 * `state.busy` is not reachable from a case, and the tile's `disabled` is the
 * same flag drawn: `render.ts` disables every tile while an insert runs. A case
 * that stops before this leaves an insert in flight, and the `keep()` at the
 * end of it writes localStorage during whatever case runs next.
 */
async function idle(pane: HTMLElement): Promise<void> {
  await waitFor("the pane to stop being busy", () => {
    const tiles = Array.from(pane.querySelectorAll<HTMLButtonElement>('[data-action="tile"]'));
    // At least one, or this is a `some` over an empty list answering "not
    // busy" for a pane that has not drawn yet — a wait that cannot wait.
    return tiles.length > 0 && !tiles.some((t) => t.disabled);
  });
  await settle();
}

/** Every category open, for a case whose element is not in the first one. */
function showEveryCategory(pane: HTMLElement): void {
  for (const head of Array.from(pane.querySelectorAll<HTMLElement>('[data-action="category"]'))) {
    if (head.getAttribute("aria-expanded") === "false") head.click();
  }
}

/**
 * Every listener a booted pane put on `document`, so each case starts alone.
 *
 * `openPane` imports `main.ts` fresh for each case, and the pane binds its
 * click, key and focus handlers to `document` — which survives the new body.
 * Left alone, the fifth case's click reaches five panes, four of them holding
 * the state of a test that has already finished, and the last one to redraw
 * wins. That is not a flaky test, it is a test asserting about the wrong pane.
 */
const bound: [string, EventListener, AddEventListenerOptions | undefined][] = [];
const addToDocument = document.addEventListener.bind(document);
document.addEventListener = ((type: string, fn: EventListener, options?: AddEventListenerOptions) => {
  bound.push([type, fn, options]);
  addToDocument(type, fn, options);
}) as typeof document.addEventListener;

/**
 * The same, for `window`.
 *
 * The pane binds its scroll listener there rather than on `document`, because
 * the pane scrolls the document rather than a box of its own. Tracking only
 * `document` left every pane ever opened still listening for scrolls, each with
 * its own module instance and its own idea of where the list was — and the
 * cases below, which reopen the pane on purpose, are exactly the ones that
 * notice.
 */
const boundToWindow: [string, EventListener][] = [];
const addToWindow = window.addEventListener.bind(window);
window.addEventListener = ((type: string, fn: EventListener, options?: AddEventListenerOptions) => {
  boundToWindow.push([type, fn]);
  addToWindow(type, fn, options);
}) as typeof window.addEventListener;

/**
 * Detach every pane opened so far, so the NEXT `openPane` starts alone.
 *
 * `afterEach` does this between cases. A case that reopens the pane several
 * times — which is what "remembers per deck" has to do — needs it between the
 * opens too: a stale pane's handlers are still on `document`, still hold the
 * previous deck's bucket, and would write the new deck's search into the old
 * deck's storage. Which is the bug this file's own comment above warns about,
 * found again the first time a case reopened the pane twice.
 */
function detachPanes(): void {
  // With its options, because a listener taken off without the `capture` it was
  // put on with is not taken off at all.
  for (const [type, fn, options] of bound.splice(0)) document.removeEventListener(type, fn, options);
  for (const [type, fn] of boundToWindow.splice(0)) window.removeEventListener(type, fn);
}

/**
 * Wait until nothing is still DRAWING into the pane.
 *
 * `main.ts` resolves its root with `document.getElementById("pane")` at draw
 * time rather than capturing it at boot, which is right for the add-in — there
 * is only ever one pane — and is the thing that leaks here. `openPane` builds a
 * fresh body and re-imports the module, so a case can leave a previous pane's
 * `load()` chain in flight; when it finishes it calls `set` → `draw` → `root()`
 * and finds the NEXT case's `#pane`, which it then empties and redraws with its
 * own state. `detachPanes` cannot stop that: it unbinds listeners, and this is
 * not a listener.
 *
 * What that looked like: the storage cases failing about one full-suite run in
 * five with `expected '' to be 'boxes'`, while the store demonstrably held
 * `"query":"boxes"` under that deck's own key at the moment of the assertion.
 * The search box was on screen and empty because a DEAD pane had drawn it.
 *
 * Waited on the effect rather than on a delay: the observer resets a short
 * window on every mutation of the pane, so this returns once the drawing has
 * actually stopped, however long the boot took on a busy machine. The cap is
 * there so a case that genuinely never settles fails as itself rather than
 * hanging the file.
 */
function quiet(still = 60, cap = 3000): Promise<void> {
  const node = document.getElementById("pane");
  if (!node) return Promise.resolve();
  return new Promise<void>((resolve) => {
    let timer: ReturnType<typeof setTimeout>;
    const observer = new MutationObserver(() => {
      clearTimeout(timer);
      timer = setTimeout(done, still);
    });
    const hard = setTimeout(done, cap);
    function done(): void {
      clearTimeout(timer);
      clearTimeout(hard);
      observer.disconnect();
      resolve();
    }
    timer = setTimeout(done, still);
    observer.observe(node, { childList: true, subtree: true, attributes: true, characterData: true });
  });
}

afterEach(async () => {
  // Cancel a pending preview FIRST. Focusing or hovering a tile arms
  // `previewAfterDelay`, which is a third of a second — five times `quiet`'s
  // still-window — so the pane can be perfectly still, this teardown can run,
  // and the timer then fires into the NEXT case, redrawing its pane from a
  // dead one's state. The pane binds `mouseleave` on `document` to
  // `closePreview`, which is exactly the cancel, so this asks it the way a
  // user leaving the pane would rather than reaching into the module.
  document.dispatchEvent(new MouseEvent("mouseleave", { bubbles: true }));
  // BEFORE the teardown, so a pane still finishing its boot draws into its own
  // case's DOM and writes its own case's storage, rather than the next one's.
  await quiet();
  detachPanes();
  vi.unstubAllGlobals();
  document.documentElement.removeAttribute("data-theme");
  readiness = { ok: true, detail: "fine" };
  indexMode = "fail";
  bothSizes = false;
  opened.length = 0;
  externalOpens = true;
  deckBase64 = undefined;
  host.slides = 3;
  host.cycles = 0;
  host.grown = 0;
  host.refuseAt = 0;
  host.namesSlides = true;
  host.listsIds = true;
  host.supports15 = true;
  host.selected.length = 0;
  host.selectAnswers = undefined;
  host.current = undefined;
  host.creationId = 4242;
  host.held = 0;
  host.removed.length = 0;
  host.refuseRemoval = false;
  host.refuseRemovalAt = 0;
  host.countRaises = false;
  host.countCalls = 0;
  host.missCountAt = 0;
  host.url = undefined;
  host.holdRead = undefined;
  host.duringRead = undefined;
  host.afterRead = undefined;
  host.onNextListing = undefined;
  host.spliceHold = undefined;
  host.followed = 0;
  host.selectedSlides = undefined;
  host.slideIdCalls = 0;
  host.slideIdSwapFrom = 0;
  // Back to a deck derived from the slide count, so a case that reordered one
  // cannot leave the next case driving somebody else's deck.
  host.ids = undefined;
  host.duringInsert = undefined;
  host.noticesSeen.length = 0;
  // The scroll cases fake this, and a value left behind is the next case's
  // pane booting onto somebody else's scroll position.
  Object.defineProperty(window, "scrollY", { value: 0, configurable: true });
  spliced.length = 0;
  storeFetches.length = 0;
  window.localStorage.clear();
});

describe("what this deck already uses", () => {
  /** A two-slide deck with one library element stamped onto the first. */
  async function deckWithOneBox(): Promise<string> {
    const pkg = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }]));
    const doc = await pkg.doc("ppt/slides/slide1.xml");
    const shape = doc.getElementsByTagName("p:sp")[0] as unknown as Element;
    await writeShapeTags(pkg, "ppt/slides/slide1.xml", shape, [
      [TAG_ELEMENT, "one-box"],
      [TAG_CATALOGUE, "v1"],
    ]);
    return pkg.toBase64();
  }

  /**
   * Click "See what this deck already uses" and wait for the answer.
   *
   * Polled rather than settled a fixed number of times: the read opens a zip
   * and walks every slide, which is more turns of the event loop than a
   * `setTimeout(0)` or two — and a test that guessed the number would pass or
   * fail on how fast the machine is.
   */
  async function openAndAsk(): Promise<HTMLElement> {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="used"]') as HTMLElement).click();
    await waitFor(
      '"Used in this deck" to answer, either way',
      () => pane.querySelector(".used-head") ?? pane.querySelector(".notice"),
    );
    return pane;
  }

  it("does not read the deck until it is asked to", async () => {
    // The whole reason the section starts closed: reading it means reading the
    // user's entire presentation, and how long that takes on a big one is still
    // an open question in the design.
    indexMode = "ok";
    deckBase64 = await deckWithOneBox();
    const pane = await openPane();
    await settle();
    expect(pane.querySelector(".used-list")).toBeNull();
    expect(pane.querySelector('[data-action="used"]')?.textContent).toBe("See what this deck already uses");
  });

  it("names the elements it finds, and says which slides they are on", async () => {
    deckBase64 = await deckWithOneBox();
    const pane = await openAndAsk();
    const row = pane.querySelector(".used-row");
    expect(row?.querySelector(".used-name")?.textContent).toBe("One box");
    expect(row?.querySelector(".used-where")?.textContent).toBe("slide 1");
  });

  it("moves the slide numbers a NEW slide pushed down", async () => {
    /**
     * Those numbers are jump controls, so a stale one does not merely read
     * wrong: `jumpTo` turns it into a position at the last moment and
     * `jumpOutcome` reports success, because the host really did go to the
     * slide the row named. The user is sent to somebody else's slide and told
     * it worked.
     *
     * Stood on slide 1 with the gear on "As a new slide", so the new slide
     * lands at 2 and the stamp that was on 2 is now on 3.
     */
    const pkg = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }]));
    const doc = await pkg.doc("ppt/slides/slide2.xml");
    const shape = doc.getElementsByTagName("p:sp")[0] as unknown as Element;
    await writeShapeTags(pkg, "ppt/slides/slide2.xml", shape, [
      [TAG_ELEMENT, "one-box"],
      [TAG_CATALOGUE, "v1"],
    ]);
    deckBase64 = await pkg.toBase64();
    host.current = { index: 0, id: "256" };

    const pane = await openAndAsk();
    expect(pane.querySelector(".used-where")?.textContent, "the stamp starts on slide 2").toBe("slide 2");

    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    (pane.querySelector('[data-action="target"][data-value="new"]') as HTMLElement).click();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await idle(pane);

    // One row for `one-box`, now naming both the slide it was on — pushed from
    // 2 to 3 — and the new slide it just landed on.
    const where = pane.querySelector(".used-where")?.textContent ?? "";
    expect(where, "the old use moved with the deck").toContain("3");
    expect(where, "and the new one is named too").toContain("2");
  });

  it("keeps the row when the undone insert was not what put the element there", async () => {
    /**
     * `withInsert` keeps ONE number per slide, so inserting an element onto a
     * slide it is already on leaves the list identical — and the undo then
     * struck that number, reporting an element the pane can still see in the
     * deck as absent. "Nothing from the library is in this deck yet" over a
     * slide holding it, and the "Remove from 1 slide" button gone with the row.
     *
     * Two clicks on one tile reach it: the stamp is on slide 1, the user is
     * standing on slide 1, the gear is on "onto this slide".
     */
    deckBase64 = await deckWithOneBox();
    host.current = { index: 0, id: "256" };
    const pane = await openAndAsk();
    expect(pane.querySelector(".used-where")?.textContent, "the stamp starts on slide 1").toBe("slide 1");

    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await idle(pane);
    expect(pane.querySelector(".used-where")?.textContent, "a second copy on a listed slide").toBe("slide 1");

    (pane.querySelector('[data-action="undo"]') as HTMLElement).click();
    await waitFor("the undo to reach a positional delete", () => host.removed.length > 0);
    await idle(pane);

    expect(pane.querySelector(".used-list"), "the row went with the undo").not.toBeNull();
    expect(pane.querySelector(".used-where")?.textContent, "and it still names the slide").toBe("slide 1");
  });

  it("does not delete by position when the slot moved during the undo itself", async () => {
    /**
     * The undo puts the user's original slide back and then takes the rebuilt
     * one away. The first half aims BY ID — `slideIdAt(plan.after)`, then
     * `insertPackage(original, targetId)` — and the second half is positional,
     * `removeSlideAt(plan.remove)`.
     *
     * For an "onto this slide" insert `plan.after` and `plan.remove` are the
     * SAME index, so the id read for the insert names the very slide the delete
     * then takes. Nothing compared the two, and a slide dragged into that slot
     * between them meant the original was restored after a stranger's slide and
     * the stranger's slide deleted — with the count agreeing, because the undo
     * adds one and removes one either way.
     *
     * This closes the window INSIDE the undo, which is the one it can close.
     * The window from the insert to the button being pressed is not closed by
     * this and cannot be by an id: the slide the undo deletes is one the add-in
     * created, and `CLAUDE.md` records that a slide the run just added does not
     * resolve by id on the web, so the pane never held one for it.
     */
    deckBase64 = await deckWithOneBox();
    host.current = { index: 0, id: "256" };
    const pane = await openAndAsk();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await idle(pane);
    expect(pane.querySelector('[data-action="undo"]'), "the insert armed an undo").not.toBeNull();

    const before = host.removed.length;
    // The undo's own reads start here: the first is the insert half's target,
    // the second is the read-back this is about. Before the fix there is no
    // second call, so this changes nothing and the delete goes ahead.
    host.slideIdSwapFrom = host.slideIdCalls + 2;

    (pane.querySelector('[data-action="undo"]') as HTMLElement).click();
    await idle(pane);

    expect(host.removed.length, "the undo deleted by position after the slot had changed hands").toBe(before);
  });

  it("says the deck holds nothing rather than showing an empty space", async () => {
    // "Asked and empty" and "not asked" are different facts, and the pane has
    // to be able to tell the user which one it is.
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openAndAsk();
    expect(pane.querySelector(".used-head")?.textContent).toBe("Nothing from the library is in this deck yet");
  });

  it("goes to the slide when its number is clicked, and says so only once the host was seen there", async () => {
    deckBase64 = await deckWithOneBox();
    const pane = await openAndAsk();
    const go = pane.querySelector<HTMLButtonElement>('[data-action="jump"]');
    expect(go?.dataset["value"]).toBe("1");
    go?.click();
    await settle();
    // slideIdAt(0) answers "256" in this harness; that is the id the host was asked for.
    expect(host.selected).toEqual(["256"]);
    expect(document.getElementById("announcer")?.textContent).toBe("Slide 1");
    expect(pane.querySelector(".notice")).toBeNull();
  });

  it("claims nothing when the read-back names another slide", async () => {
    deckBase64 = await deckWithOneBox();
    host.selectAnswers = { supported: true, selected: ["999#1"] };
    const pane = await openAndAsk();
    pane.querySelector<HTMLButtonElement>('[data-action="jump"]')?.click();
    await settle();
    expect(pane.querySelector(".notice")?.textContent).toBe(
      "PowerPoint did not move to slide 1. Click slide 1 in the strip.",
    );
    expect(document.getElementById("announcer")?.textContent).not.toBe("Slide 1");
  });

  it("leaves the numbers as text on a host below PowerPointApi 1.5", async () => {
    deckBase64 = await deckWithOneBox();
    host.supports15 = false;
    const pane = await openAndAsk();
    expect(pane.querySelector('[data-action="jump"]')).toBeNull();
    expect(pane.querySelector(".used-where")?.textContent).toBe("slide 1");
  });

  it("opens every category when Open all is clicked, and remembers it", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    const expanded = () =>
      [...pane.querySelectorAll('[data-action="category"]')].filter(
        (head) => head.getAttribute("aria-expanded") === "true",
      ).length;
    // One, not none: this deck has never been seen, so the pane opens the top
    // category rather than showing a column of shut headings with nothing under
    // them. "Open all" still has something left to do, which is the point of
    // checking it here.
    expect(expanded()).toBe(1);
    pane.querySelector<HTMLElement>('[data-action="open-all"]')?.click();
    await settle();
    // Both categories the stub library carries, and the control has gone.
    expect(expanded()).toBe(2);
    expect(pane.querySelector('[data-action="open-all"]')).toBeNull();
    // Written through to the browser's storage, like any other open category.
    const kept = JSON.parse(localStorage.getItem("ssf-slide-elements") ?? "{}") as { open?: string[] };
    expect(kept.open?.sort()).toEqual(["boxes", "stamps"]);
  });

  it("keeps saying it was never asked when the read fails", async () => {
    // Not an empty list: an empty list is a claim about the deck, and this is a
    // failure to look at it.
    deckBase64 = undefined;
    const pane = await openAndAsk();
    expect(pane.querySelector(".notice")?.textContent).toContain("could not be read");
    expect(pane.querySelector('[data-action="used"]')?.textContent).toBe("See what this deck already uses");
  });
});

describe("the two links out of the gear", () => {
  /** Open the pane with a library, open the gear, and click one of the links. */
  async function click(action: string): Promise<HTMLElement> {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    (pane.querySelector(`[data-action="${action}"]`) as HTMLElement).click();
    return pane;
  }

  it("sends the support page the build, the host and the platform — and nothing else", async () => {
    await click("report");
    // One URL, however many times it was asked for: every `openPane` in this
    // file leaves its own click listener on `document`, so a click can reach
    // several boots of the pane at once. What matters is that they all agree.
    expect(new Set(opened).size).toBe(1);
    const url = new URL(opened[0] as string);
    expect(url.pathname).toBe("/support.html");
    // The pane is served from the site, so the links go to the site it came
    // from rather than to an address written into the code.
    expect(url.origin).toBe(window.location.origin);
    expect([...url.searchParams.keys()].sort()).toEqual(["host", "platform"]);
    expect(url.searchParams.get("host")).toBe("PowerPoint");
    expect(url.searchParams.get("platform")).toBe("PC");
    // No build in a test runner: `__BUILD_STAMP__` is a define the bundler
    // replaces, and an absent one is left out rather than sent as "unknown".
  });

  it("opens the catalogue page, and closes the gear behind it", async () => {
    const pane = await click("catalogue");
    expect(opened[0]).toBe(`${window.location.origin}/catalogue.html`);
    expect(pane.querySelector(".gear-panel")).toBeNull();
  });

  it("says where to go when the host will not open a window, instead of doing nothing", async () => {
    // The failure that matters: a click that silently does nothing leaves the
    // user with no way to reach the page at all.
    externalOpens = false;
    const pane = await click("catalogue");
    const notice = pane.querySelector(".notice")?.textContent ?? "";
    expect(notice).toContain("would not open a browser window");
    expect(notice).toContain("/catalogue.html");
  });
});

describe("booting the pane", () => {
  it("draws the loading step first, with its one disabled primary", async () => {
    // The index is left HANGING on purpose: a mocked failure settles before the
    // import returns, so the loading screen would never be observable and this
    // case would silently be asserting about the problem screen instead.
    indexMode = "hang";
    const pane = await openPane();
    expect(pane.querySelector("h1")?.textContent).toBe("Loading the library");
    const button = pane.querySelector("button.primary") as HTMLButtonElement;
    expect(button.disabled).toBe(true);
  });

  it("says why when the host is below the floor, and draws no button", async () => {
    readiness = { ok: false, detail: "this PowerPoint is too old" };
    const pane = await openPane();
    expect(pane.querySelector("p.blocked")?.textContent).toBe("this PowerPoint is too old");
    expect(pane.querySelector("button")).toBeNull();
  });

  it("makes the live region once, outside the pane", async () => {
    await openPane();
    const regions = document.querySelectorAll("#announcer");
    expect(regions.length).toBe(1);
    const region = regions[0] as HTMLElement;
    expect(region.closest("#pane")).toBeNull();
    expect(region.getAttribute("role")).toBe("status");
    expect(region.getAttribute("aria-live")).toBe("polite");
  });

  it("puts the build on the document, where a reader can find it and a screenshot cannot", async () => {
    /**
     * It used to be painted in the header. The owner asked for it out of the
     * AppSource screenshot on 2026-09-15, and `docs/LISTING.md` forbids
     * retouching the picture — so the stamp had to leave the pane rather than
     * leave the image.
     *
     * It still has to be SOMEWHERE. PowerPoint caches the pane's HTML for about
     * ten minutes, so a round opened too soon after a deploy tests code the host
     * never fetched and reads as a clean run of the wrong build; this project
     * used the stamp twice on 2026-09-14 for exactly that. An attribute is
     * invisible to a user and to a capture, and still there for devtools, a
     * support request, or a driver reading the DOM.
     */
    vi.stubGlobal("__BUILD_STAMP__", "abc1234");
    await openPane();
    expect(document.documentElement.getAttribute("data-build")).toBe("abc1234");
    // And nothing is drawn: the whole point is that a capture cannot see it.
    expect(document.querySelector("header .build")).toBeNull();
    expect(document.querySelector("header")?.textContent ?? "").not.toContain("abc1234");
  });

  it("stamps nothing when there is no build to stamp", async () => {
    // The attribute goes on the ROOT element, and jsdom hands every case in
    // this file the same document — so the case above leaves its stamp behind
    // and this one would pass or fail on the order the two happened to run in.
    // Cleared here rather than relied upon: a real pane gets a fresh document
    // on every load, and a test that depends on its neighbour is not a test.
    document.documentElement.removeAttribute("data-build");
    await openPane();
    expect(document.documentElement.hasAttribute("data-build")).toBe(false);
  });

  it("follows PowerPoint's theme, not the browser's", async () => {
    await openPane("#1f1f1f");
    expect(document.documentElement.getAttribute("data-theme")).toBe("dark");
    await openPane("#ffffff");
    expect(document.documentElement.getAttribute("data-theme")).toBe("light");
  });

  it("leaves the theme alone when the host does not say", async () => {
    await openPane();
    expect(document.documentElement.getAttribute("data-theme")).toBeNull();
  });
});

describe("when the library does not arrive", () => {
  it("ends on a screen that says so and offers a retry, never a blank one", async () => {
    const pane = await openPane();
    await settle();
    expect(pane.querySelector("h1")?.textContent).toBe("The library did not load");
    expect(document.getElementById("announcer")?.textContent, "the failure was never announced").toContain(
      "The library did not load",
    );
    const button = pane.querySelector("button.primary") as HTMLButtonElement;
    expect(button.textContent).toBe("Try again");
    expect(button.disabled).toBe(false);
    expect(pane.querySelector("p.blocked")?.textContent).toContain("the site did not answer");
  });

  it("says it again when trying again fails the same way", async () => {
    // A live region is read on CHANGE, and both failures are the same words.
    const pane = await openPane();
    await settle();
    const said: string[] = [];
    const region = document.getElementById("announcer") as HTMLElement;
    const watch = new MutationObserver(() => said.push(region.textContent ?? ""));
    watch.observe(region, { childList: true, characterData: true, subtree: true });
    (pane.querySelector("button.primary") as HTMLElement).click();
    await settle();
    watch.disconnect();
    expect(said.at(-1), "the second failure was silent").toContain("The library did not load");
  });
});

describe("when it does arrive", () => {
  it("shows the library, and admits it could not tell which slide the user is on", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    expect(pane.querySelector("h1")?.textContent).toBe("Slide elements");
    // `currentSlide` answers undefined here, and the pane says so rather than
    // quietly aiming at the first slide.
    expect(pane.querySelector(".slide")?.textContent).toMatch(/did not say/i);
  });

  /**
   * The pane opens the top category on a deck it has never seen, and the top
   * category has to be the top of the library that MATCHES the deck.
   *
   * The choice used to be made once, against the provisional 16:9 library the
   * pane draws while the deck is still being measured, and was never revisited
   * when the real library replaced it. On a deck of another shape that opens
   * whichever category happened to come first over in 16:9 — the wrong one when
   * the other library carries it lower down, as here, and NONE AT ALL when the
   * other library has not got that key, which puts the first screen back to the
   * column of shut headings the open exists to prevent with nothing on it saying
   * why. Nobody could see either because the two real libraries start with the
   * same category — so this case builds an index whose two libraries disagree,
   * which is what makes the wrong answer visible. Broken, it opens "boxes".
   */
  it("opens the top of the library that matches the deck, not the one it started from", async () => {
    indexMode = "ok";
    bothSizes = true;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }], {}, { cx: 9144000, cy: 6858000 })).then(
      (p) => p.toBase64(),
    );
    const pane = await openPane();
    await settle();
    // The 4:3 library is the one on screen.
    await waitFor(
      "the 4:3 library to replace the provisional one",
      () => [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')][0]?.dataset["key"] === "stamps",
    );
    const open = [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')].filter(
      (head) => head.getAttribute("aria-expanded") === "true",
    );
    expect(open.map((head) => head.dataset["key"])).toEqual(["stamps"]);
  });

  it("fetches an insert's parts from the library it read the markup from", async () => {
    /**
     * `store` is a module-level `let` and `load()` REASSIGNS it once
     * `deckShape()` has answered, to the size the deck turned out to be. That
     * await is exactly the window in which the tiles are on screen and
     * clickable — deliberately, so the pane stays usable while the deck is
     * measured — and it is a whole `getFileAsync`: `timeout.ts` records 874 ms
     * on a healthy web session and 40 s on a degraded one.
     *
     * Both of `insert`'s uses read that module-level binding, and the second is
     * the closure the splice calls from inside `carry`, several awaits deep. So
     * an insert begun against the provisional 16:9 library could fetch its
     * carried parts from `catalogue/4x3/parts/…` once the swap landed.
     *
     * Measured on the committed catalogue, 2026-09-23: 47 part paths exist
     * under BOTH sizes and 44 of them hold DIFFERENT bytes — the other
     * library's chart, workbook or picture, into the user's deck, with no error
     * at all. The paths that exist under one size only answer 404, `part`
     * returns undefined, and the splice raises "the catalogue has no part …",
     * naming a part the catalogue has.
     */
    indexMode = "ok";
    bothSizes = true;
    host.current = { index: 0, id: "256" };
    // A 4:3 deck, so the real library is NOT the provisional 16:9 one.
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }], {}, { cx: 9144000, cy: 6858000 })).then(
      (p) => p.toBase64(),
    );
    // Hold the deck read `deckShape` starts with, so the pane is sitting on the
    // provisional library with its tiles live — the state this is about.
    let releaseDeck = (): void => undefined;
    host.holdRead = new Promise<void>((r) => {
      releaseDeck = r;
    });
    // And hold the splice just before it fetches its part, so that fetch lands
    // AFTER the swap rather than before it.
    let releaseSplice = (): void => undefined;
    host.spliceHold = new Promise<void>((r) => {
      releaseSplice = r;
    });

    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    pane.querySelector<HTMLElement>('[data-action="tile"][data-id="one-box"]')?.click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);

    // The deck turns out to be 4:3, so `load` swaps the module-level store.
    releaseDeck();
    // The FIRST category, not merely the presence of one: both libraries in
    // this index carry "stamps", so `.some(...)` is already true of the
    // provisional 16:9 one and would not have waited for anything. The 4:3
    // library is the one that leads with it.
    await waitFor(
      "the 4:3 library to replace the provisional one",
      () => [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')][0]?.dataset["key"] === "stamps",
    );

    // Only now does the in-flight insert fetch its carried part.
    releaseSplice();
    await idle(pane);

    const sizes = [...new Set(storeFetches.map((f) => f.size))];
    expect(
      storeFetches.some((f) => f.what === "part"),
      "the splice never fetched a part",
    ).toBe(true);
    expect(sizes, "the insert took its markup and its parts from different libraries").toEqual(["16:9"]);
  });

  it("follows the selection even when the deck could not be read at boot", async () => {
    // The two are independent: one reads the FILE, the other subscribes to an
    // EVENT. `load` returned early on a deck read it could not do and took the
    // subscription with it, so the line under the header stayed on whatever it
    // said at boot for the rest of the session however much the user clicked —
    // silently, because nothing on screen tells a line that is right from one
    // that stopped being asked. A deck read is the likelier of the two to fail:
    // section 13's sixth open question is how long one takes on a 50 MB deck.
    indexMode = "ok";
    deckBase64 = undefined; // so `readDeck` rejects and `deckShape` answers nothing
    const pane = await openPane();
    await settle();
    expect(pane.querySelector("h1")?.textContent, "the library still arrived").toBe("Slide elements");
    expect(host.followed, "the pane stopped listening for slide changes").toBeGreaterThan(0);
  });

  it("subscribes exactly once when the deck DID read, because both call sites are the same one", async () => {
    // The pair: `follow` is idempotent, which is what lets the failure path
    // above stand beside the call at the end of `load`.
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    await openPane();
    await waitFor("the boot chain to reach the subscription", () => host.followed > 0);
    // And no second one after everything else has had a chance to run.
    await settle();
    expect(host.followed).toBe(1);
  });
});

describe("pressing a tile", () => {
  /**
   * The defect this exists for was invisible to every other test here and to
   * the shot audit, and it made the product do nothing at all.
   *
   * Most of a tile is the ghost DRAWING, which is an `<svg>`, and an SVG
   * element is not an `HTMLElement`. The click handler walked up from
   * `event.target` only when that target was an `HTMLElement`, so a click on
   * the picture — which is where a user clicks — resolved to no action and the
   * pane sat there. Every test passed because jsdom's `.click()` was being
   * called on the BUTTON, which is the one part of a tile a user is least
   * likely to hit.
   *
   * So this dispatches from the svg, the way a real pointer does. The host is
   * mocked, so the insert cannot finish — and that is the point. "The insert
   * was refused" is written in one place, inside the insert's own catch, so
   * seeing it is proof the click got that far.
   */
  it("reaches the insert when the click lands on the ghost drawing, not the button", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();

    showFirstCategory(pane);
    const ghost = pane.querySelector("svg.ghost");
    expect(ghost, "no tile drawing to click").not.toBeNull();
    expect(ghost).not.toBeInstanceOf(HTMLElement);

    ghost?.dispatchEvent(new MouseEvent("click", { bubbles: true }));
    await waitFor("the insert to reach a footer", () => pane.querySelector(".outcome"));

    expect(pane.querySelector(".outcome")?.textContent).toContain("The insert was refused");
  });

  it("still reaches it from the button itself", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    pane.querySelector<HTMLElement>('[data-action="tile"]')?.click();
    await waitFor("the insert to reach a footer", () => pane.querySelector(".outcome"));
    expect(pane.querySelector(".outcome")?.textContent).toContain("The insert was refused");
  });
});

/**
 * What a real mouse does to a tile, in the order a browser does it.
 *
 * `.click()` fires a click and nothing else. A hand presses first, the press
 * moves the focus, and only then does the button come up — and the browser
 * fires the click only if the element pressed is still there to be released on.
 */
describe("a mouse button held on the pane", () => {
  async function tileReady(): Promise<{ pane: HTMLElement; tile: HTMLElement }> {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    return { pane, tile: pane.querySelector('[data-action="tile"]') as HTMLElement };
  }

  function press(tile: HTMLElement): void {
    tile.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, button: 0, buttons: 1 }));
    tile.focus();
  }

  it("keeps the tile under the pointer until the button is let go, so the FIRST click inserts", async () => {
    const { pane, tile } = await tileReady();
    press(tile);
    expect(tile.isConnected, "the press redrew the pane from under the pointer").toBe(true);
    tile.dispatchEvent(new MouseEvent("mouseup", { bubbles: true, button: 0 }));
    expect(tile.isConnected, "the release redrew before the click that follows it").toBe(true);
    tile.click();
    await waitFor("the insert to reach a footer", () => pane.querySelector(".outcome"));
  });

  it("draws what it held back once the button is up", async () => {
    // Released somewhere that is not a click: the choice the press made still
    // has to reach the screen.
    const { pane, tile } = await tileReady();
    press(tile);
    expect(pane.querySelector('[data-action="tile"][aria-current="true"]'), "drawn while held").toBeNull();
    document.dispatchEvent(new MouseEvent("mouseup", { bubbles: true, button: 0 }));
    // At once, and not when the preview's own timer next happens to redraw.
    await settle();
    await settle();
    expect(pane.querySelector('[data-action="tile"][aria-current="true"]'), "never drawn").not.toBeNull();
  });

  it("notices a release it was never told about", async () => {
    // Let go outside the task pane: no `mouseup` arrives, and a flag left up
    // would freeze the pane for good. The next move says no button is down.
    const { pane, tile } = await tileReady();
    press(tile);
    document.dispatchEvent(new MouseEvent("mousemove", { bubbles: true, buttons: 1 }));
    await settle();
    expect(pane.querySelector('[data-action="tile"][aria-current="true"]'), "still held, so still waiting").toBeNull();
    document.dispatchEvent(new MouseEvent("mousemove", { bubbles: true, buttons: 0 }));
    await settle();
    await settle();
    expect(pane.querySelector('[data-action="tile"][aria-current="true"]'), "frozen for good").not.toBeNull();
  });

  it("does not hold anything back for a right-click", async () => {
    const { pane, tile } = await tileReady();
    tile.dispatchEvent(new MouseEvent("mousedown", { bubbles: true, button: 2, buttons: 2 }));
    tile.focus();
    expect(pane.querySelector('[data-action="tile"][aria-current="true"]')).not.toBeNull();
  });
});

describe("a deck reordered while its bytes were being read", () => {
  /**
   * The bytes are cut by POSITION and aimed by id. Between the two is a read
   * that has taken 40 seconds on a degraded web session, and a slide dragged in
   * that window put one slide's copy in and took a different slide out.
   */
  async function ready(id: string): Promise<{ pane: HTMLElement; tile: HTMLElement }> {
    indexMode = "ok";
    host.slides = 6;
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    await quiet();
    showEveryCategory(pane);
    return { pane, tile: pane.querySelector(`[data-action="tile"][data-id="${id}"]`) as HTMLElement };
  }

  it("refuses the insert, touches nothing, and says why", async () => {
    const { pane, tile } = await ready("one-box");
    host.duringRead = () => moveSlide(4, 2);
    tile.click();
    await waitFor("the insert to answer", () => pane.querySelector(".outcome"));
    await idle(pane);
    expect(host.cycles, "a package was handed to a deck it was not cut from").toBe(0);
    expect(host.removed).toEqual([]);
    const said = pane.querySelector(".outcome")?.textContent ?? "";
    expect(said).toContain("changed places while it was being read, so nothing was inserted. Try again.");
  });

  it("refuses the insert when the slide is dragged just AFTER the read", async () => {
    // Every listing of the read agrees with every other. What has moved is the
    // slide the user is on, which is asked for next: its position now names a
    // different slide in the bytes.
    const { pane, tile } = await ready("one-box");
    host.afterRead = () => {
      moveSlide(4, 0);
      host.current = { index: 1, id: "256" };
    };
    tile.click();
    await waitFor("the insert to answer", () => pane.querySelector(".outcome"));
    await idle(pane);
    expect(host.cycles, "another slide's copy went in for the user's").toBe(0);
    expect(host.removed).toEqual([]);
    expect(pane.querySelector(".outcome")?.textContent).toContain("so nothing was inserted. Try again.");
  });

  it("refuses a run over several slides in the same window", async () => {
    const { pane, tile } = await ready("markeringer-1");
    host.selectedSlides = [1, 3];
    host.afterRead = () => moveSlide(4, 0);
    tile.click();
    await waitFor("the run to answer", () => pane.querySelector(".outcome"));
    await idle(pane);
    expect(host.cycles, "a run began on a deck it was not planned from").toBe(0);
    expect(pane.querySelector(".outcome")?.textContent).toContain("so nothing was inserted. Try again.");
  });

  it("goes ahead when the host will not list its slides, which is not evidence of a move", async () => {
    const { pane, tile } = await ready("one-box");
    host.listsIds = false;
    tile.click();
    await waitFor("the insert to answer", () => pane.querySelector(".outcome"));
    await idle(pane);
    expect(host.cycles).toBe(1);
  });
});

describe("the shortcut to the search box", () => {
  it("leaves the browser's own shortcuts alone and still answers a shifted slash", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    const slash = (init: KeyboardEventInit): boolean => {
      (document.activeElement as HTMLElement | null)?.blur();
      const event = new KeyboardEvent("keydown", { key: "/", bubbles: true, cancelable: true, ...init });
      document.body.dispatchEvent(event);
      return event.defaultPrevented;
    };
    expect(slash({ ctrlKey: true })).toBe(false);
    expect(slash({ metaKey: true })).toBe(false);
    expect(slash({ altKey: true })).toBe(false);
    expect(slash({ shiftKey: true }), "a Danish keyboard types / with Shift").toBe(true);
    expect((document.activeElement as HTMLElement).dataset["action"]).toBe("search");
    expect(pane.isConnected).toBe(true);
  });
});

describe("a suggested name", () => {
  it("is remembered as the search it becomes, like one that was typed", async () => {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    const search = pane.querySelector('[data-action="search"]') as HTMLInputElement;
    search.value = "markr circle";
    search.dispatchEvent(new Event("input", { bubbles: true }));
    const guess = pane.querySelector('[data-action="guess"]') as HTMLElement;
    expect(guess, "nothing was suggested").not.toBeNull();
    guess.click();
    const kept = Object.values({ ...window.localStorage }).join();
    expect(kept).toContain(`"query":"${guess.dataset["value"] ?? guess.textContent}"`);
  });
});

describe("a bucket holding JSON that is not an object", () => {
  it("opens on an empty pane rather than not at all", async () => {
    indexMode = "ok";
    window.localStorage.setItem("ssf-slide-elements", "null");
    const pane = await openPane();
    await settle();
    await waitFor("the library to be drawn", () => pane.querySelector('[data-action="category"]'));
  });
});

describe("the stub keeps up with the module it stands in for", () => {
  /**
   * A double that is missing an export does not fail loudly.
   *
   * It fails as `undefined is not a function`, deep inside whichever path
   * happens to call it — and only if a test reaches that path at all. Three
   * exports were added to `src/office/powerpoint.js` and not to the stub
   * above, and every test here stayed green, because the one path that would
   * have called them returns early in a test runner.
   *
   * So the stub is held against the real module's own list of exports, read
   * off the source rather than imported: importing it would load Office.js.
   */
  it("stands in for every function the real module exports", async () => {
    const source = readFileSync("src/office/powerpoint.ts", "utf8");
    const exported = [...source.matchAll(/^export (?:async )?function (\w+)/gm)].map((m) => m[1] ?? "");
    expect(exported.length, "no exports found — the pattern has stopped matching").toBeGreaterThan(5);
    const stub = await import("../src/office/powerpoint.js");
    for (const name of exported) {
      expect(Object.keys(stub), `the stub has no ${name}`).toContain(name);
    }
  });
});

describe("the other insert target, on right-click", () => {
  async function openWithTiles(): Promise<HTMLElement> {
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    // The library's one category starts collapsed; open it so there is a tile.
    showFirstCategory(pane);
    return pane;
  }

  const rightClick = (node: HTMLElement): boolean =>
    !node.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));

  it("opens on a tile, and takes the browser's own menu with it", async () => {
    const pane = await openWithTiles();
    const tile = pane.querySelector('[data-action="tile"]') as HTMLElement;
    // The event is CANCELLED — a browser menu over our own would be two menus.
    expect(rightClick(tile)).toBe(true);
    expect(pane.querySelector('[data-action="other-target"]')?.textContent).toBe("Insert as a new slide");
  });

  it("leaves the browser's menu alone everywhere else, so paste still works", async () => {
    const pane = await openWithTiles();
    const search = pane.querySelector('[data-action="search"]') as HTMLElement;
    expect(rightClick(search)).toBe(false);
    expect(pane.querySelector('[data-action="other-target"]')).toBeNull();
  });

  it("closes on Escape, before the search is cleared", async () => {
    // The Escape chain backs out of what was opened last. A menu that took the
    // search with it would cost the user their query for a menu they opened by
    // accident.
    const pane = await openWithTiles();
    const search = pane.querySelector('[data-action="search"]') as HTMLInputElement;
    // A query the fixture's one element still matches, so there is a tile to
    // right-click after the search narrows the list.
    search.value = "box";
    search.dispatchEvent(new Event("input", { bubbles: true }));
    rightClick(pane.querySelector('[data-action="tile"]') as HTMLElement);
    expect(pane.querySelector('[data-action="other-target"]')).not.toBeNull();

    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    expect(pane.querySelector('[data-action="other-target"]')).toBeNull();
    expect((pane.querySelector('[data-action="search"]') as HTMLInputElement).value).toBe("box");
  });

  it("puts the focus back on the tile when Escape closes the menu", async () => {
    /**
     * `escapeCloses` answers "menu" and the handler clears `menuFor`. The menu
     * item the focus was on is gone after the redraw, so `focusedBy` finds
     * nothing and `draw`'s own comment calls the browser's fallback right for
     * it — which puts the focus on `<body>`.
     *
     * It is not right for a DISMISSED surface. A tile a search filtered away
     * has no owner to go back to; a menu has exactly one, the tile it was
     * opened on, and that tile is still on screen. The keyboard path is the
     * one this costs: Shift+F10 opens the menu, Tab moves into it, Escape
     * closes it, and the next Tab restarts at the top of the pane instead of
     * at the tile the user was on.
     */
    const pane = await openWithTiles();
    rightClick(pane.querySelector('[data-action="tile"]') as HTMLElement);
    const item = pane.querySelector<HTMLElement>('[data-action="other-target"]') as HTMLElement;
    item.focus();
    expect(document.activeElement, "the menu item did not take the focus").toBe(item);

    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await settle();
    const active = document.activeElement as HTMLElement | null;
    expect(active?.dataset["action"], "Escape out of the menu dropped the focus").toBe("tile");
    expect(active?.dataset["id"]).toBe("one-box");
  });

  it("closes when the next click lands anywhere else", async () => {
    const pane = await openWithTiles();
    rightClick(pane.querySelector('[data-action="tile"]') as HTMLElement);
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    expect(pane.querySelector('[data-action="other-target"]')).toBeNull();
  });

  /**
   * A finger: press, hold past the long-press delay, lift. The lift raises a
   * click.
   *
   * The tile is RE-QUERIED after the hold, because opening the menu redraws the
   * pane and every `set` rebuilds its children — a node held across that is
   * detached, and events dispatched on it reach the document-level handlers not
   * at all. A first version of this held the node and the case passed with the
   * defect in place.
   */
  async function longPress(pane: HTMLElement): Promise<void> {
    const tile = (): HTMLElement => pane.querySelector('[data-action="tile"]') as HTMLElement;
    tile().dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }));
    await new Promise((resolve) => setTimeout(resolve, 600));
    const live = tile();
    live.dispatchEvent(new PointerEvent("pointerup", { pointerType: "touch", bubbles: true }));
    live.dispatchEvent(new MouseEvent("click", { bubbles: true, cancelable: true }));
  }

  it("survives the click the lifting finger produces, and inserts nothing", async () => {
    /**
     * A long press opened the menu at 500 ms; the finger lifting then raised a
     * `click`, which `onClick` used to answer by closing the menu and falling
     * into `case "tile": void insert(id)` — inserting onto the slide the user
     * is on, which is the very target the menu exists to override. The menu
     * flashed up and was gone on the lift, with an element in the deck.
     *
     * The mouse path never had it: `contextmenu` fires with no left-button
     * click after it.
     */
    const pane = await openWithTiles();
    // A selection, or the insert refuses before it reaches the splice and the
    // count below is 0 whatever the click did.
    host.current = { index: 0, id: "256" };
    await longPress(pane);
    await settle();
    await settle();
    expect(pane.querySelector('[data-action="other-target"]'), "the menu went with the lift").not.toBeNull();
    expect(spliced.length, "it inserted behind the menu it had just opened").toBe(0);
  });

  it("does not swallow the NEXT tap after a long press", async () => {
    // The pair. The flag is consumed by one click, and a long press whose click
    // never arrives — which is what Windows touch does, raising `contextmenu`
    // instead — must not leave it set to eat an ordinary tap.
    const pane = await openWithTiles();
    const tile = (): HTMLElement => pane.querySelector('[data-action="tile"]') as HTMLElement;
    tile().dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }));
    await new Promise((resolve) => setTimeout(resolve, 600));
    // No click at all: the gesture ended as a contextmenu on this host.
    tile().dispatchEvent(new PointerEvent("pointerup", { pointerType: "touch", bubbles: true }));
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    await settle();

    tile().dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }));
    tile().dispatchEvent(new PointerEvent("pointerup", { pointerType: "touch", bubbles: true }));
    // The click itself is the evidence: the swallow is a `preventDefault` and a
    // `return`, so a tap that still reaches the pane is one that was not eaten.
    // Asserted here rather than through the splice, because this fixture's host
    // names no selected slide and an insert refuses before it reaches one.
    const tap = new MouseEvent("click", { bubbles: true, cancelable: true });
    tile().dispatchEvent(tap);
    await settle();
    expect(tap.defaultPrevented, "an ordinary tap was swallowed").toBe(false);
  });

  it("does not swallow Enter after a long press whose click never came", async () => {
    // A touch laptop: the finger opens the menu, the keyboard answers it. Enter
    // on a button is a keydown and then a click with no pointer event before it.
    const pane = await openWithTiles();
    const tile = pane.querySelector('[data-action="tile"]') as HTMLElement;
    tile.dispatchEvent(new PointerEvent("pointerdown", { pointerType: "touch", bubbles: true }));
    await new Promise((resolve) => setTimeout(resolve, 600));
    const item = (): HTMLElement => pane.querySelector('[data-action="other-target"]') as HTMLElement;
    item().dispatchEvent(new KeyboardEvent("keydown", { key: "Enter", bubbles: true }));
    const enter = new MouseEvent("click", { bubbles: true, cancelable: true });
    item().dispatchEvent(enter);
    await settle();
    expect(enter.defaultPrevented, "Enter was taken for the finger lifting").toBe(false);
  });

  it("says aloud that PowerPoint would not name the slide", async () => {
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openWithTiles();
    host.current = undefined;
    (pane.querySelector('[data-action="tile"]') as HTMLElement).click();
    await vi.waitFor(() =>
      expect(document.getElementById("announcer")?.textContent).toContain("would not say which slide you are on"),
    );
  });
});

describe("what the menu actually inserts", () => {
  async function tileAndMenu(): Promise<HTMLElement> {
    indexMode = "ok";
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    return pane;
  }

  /** Let the insert run as far as it can with no host to talk to. */
  async function ran(): Promise<void> {
    await waitFor("the splice to be asked for", () => spliced.length > 0);
  }

  it("uses the OTHER target for that one insert, and leaves the setting alone", async () => {
    const pane = await tileAndMenu();
    const tile = pane.querySelector('[data-action="tile"]') as HTMLElement;
    tile.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    (pane.querySelector('[data-action="other-target"]') as HTMLElement).click();
    await ran();
    expect(spliced.map((s) => s.target)).toEqual(["new"]);
    // The gear still says what it said: this was one insert, not a setting.
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    expect(pane.querySelector('[data-action="target"][data-value="onto"]')?.getAttribute("aria-pressed")).toBe("true");
  });

  it("uses the setting for an ordinary click on the same tile", async () => {
    const pane = await tileAndMenu();
    (pane.querySelector('[data-action="tile"]') as HTMLElement).click();
    await ran();
    expect(spliced.map((s) => s.target)).toEqual(["onto"]);
  });
});

describe("Escape and the category chip", () => {
  /**
   * The chips narrow a search to one category, and they are drawn only while
   * there IS a search (`render.ts`: `if (state.query.trim() !== "")`). So a
   * category left picked after the search is gone is a filter with no control
   * on screen to lift it: the library stays narrowed to one category and
   * nothing says why.
   *
   * `steps.ts` states the opposite rule for this field — not carried across a
   * cleared search — and the `clear` action already honours it. The Escape
   * rung did not, which is the half a user actually presses.
   */
  async function searched(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    box.value = "e";
    box.dispatchEvent(new Event("input", { bubbles: true }));
    await settle();
    return pane;
  }

  const chips = (pane: HTMLElement): number => pane.querySelectorAll('[data-action="category-chip"]').length;
  const lit = (pane: HTMLElement): number =>
    pane.querySelectorAll('[data-action="category-chip"][aria-pressed="true"]').length;

  it("lifts the category filter when Escape clears the search", async () => {
    const pane = await searched();
    expect(chips(pane), "the search matches more than one category, or this proves nothing").toBeGreaterThan(1);

    (pane.querySelector('[data-action="category-chip"]') as HTMLElement).click();
    await settle();
    expect(lit(pane), "a category is picked").toBe(1);

    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await settle();

    // Search again: if the category survived Escape it is still narrowing the
    // library, with no chip on screen in between to have lifted it.
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    box.value = "e";
    box.dispatchEvent(new Event("input", { bubbles: true }));
    await settle();
    expect(lit(pane), "Escape left a category filtering with nothing to unpick it").toBe(0);
  });

  it("lifts it when the box is backspaced to empty, which no button was pressed for", async () => {
    // The route Escape and Clear do not cover, and the one a user actually
    // takes: delete the search rather than press anything. The chips are drawn
    // only while there is a query, so a category surviving this narrows the
    // whole library to one category with nothing on screen to say so and no
    // chip left to unpick it.
    const pane = await searched();
    (pane.querySelector('[data-action="category-chip"]') as HTMLElement).click();
    await settle();
    expect(lit(pane), "a category is picked").toBe(1);

    // Re-queried each time: every `set` rebuilds the pane's children, so a box
    // held across a redraw is a detached node whose events reach nothing.
    const type = async (text: string): Promise<void> => {
      const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
      box.value = text;
      box.dispatchEvent(new Event("input", { bubbles: true }));
      await settle();
    };

    await type("");
    // With no query the chips are gone either way, so the evidence is the
    // library itself: every category the pane knows about is drawn again.
    const headings = pane.querySelectorAll('[data-action="category"]').length;
    expect(headings, "the emptied box left the library filtered to one category").toBeGreaterThan(1);

    // And typing again does not bring the old pick back with it.
    await type("e");
    expect(lit(pane), "the category outlived the search it was narrowing").toBe(0);
  });
});

describe("the keyboard reaching the tiles", () => {
  /**
   * `docs/DESIGN.md` section 9 and `docs/MANUAL.md` both promise it: "Tab
   * reaches the tiles; the arrow keys move between them and Enter or Space
   * inserts the one you are on."
   *
   * None of it worked. Focus landing on a tile calls `set({chosen})`, `set`
   * redraws, and `render` opens with `root.textContent = ""` — so the button
   * that had just taken focus was removed from the document and focus fell back
   * to `<body>`. Tab could not get past the first tile, every arrow key landed
   * on tile 0 forever because `indexOf(document.activeElement)` was -1, and
   * Enter had nothing under it to insert.
   *
   * `draw` already puts the SEARCH caret back across the same redraw, and for
   * the same reason. This is that, for everything else.
   */
  async function browsing(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    return pane;
  }

  const focused = (): string | undefined => (document.activeElement as HTMLElement | null)?.dataset["id"];

  it("leaves ArrowLeft and ArrowRight to the search box, so the caret can move", async () => {
    // `onKey` is bound on `document` and the arrow branch ran whatever the
    // target was. `arrowTo` answers tile 0 for an `at` of -1 — which is what
    // `tiles.indexOf(activeElement)` is when the focus is in the input — so
    // ArrowLeft was cancelled and the focus thrown onto the first tile. A user
    // correcting a typo could not move the caret; the pane redrew with a
    // preview card open; and the next Enter activated the tile, which is a
    // real button, and inserted.
    const pane = await browsing();
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    box.focus();
    for (const key of ["ArrowLeft", "ArrowRight"]) {
      const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true });
      box.dispatchEvent(event);
      expect(event.defaultPrevented, `${key} was taken from the search box`).toBe(false);
      expect(document.activeElement, `${key} threw the focus out of the search box`).toBe(box);
    }
  });

  it("leaves the arrow keys alone on a control that is not a tile", async () => {
    /**
     * `onKey` exempted only ArrowLeft and ArrowRight inside the search box.
     * Everywhere else it ran `arrowTo(key, tiles.indexOf(activeElement), n)`,
     * and `indexOf` is -1 for anything that is not a tile — which `arrowTo`
     * clamps to 0. So an arrow pressed on the gear, a category heading, a tag
     * chip, the size stepper or the primary button called `preventDefault` and
     * threw the focus to the first tile at the top of the list.
     *
     * Two costs, and the second is the one a mouse user feels: the focus
     * surprise, and the cancelled key — in a 400 px pane ArrowDown is how you
     * scroll, and it did nothing but jump to tile 0.
     *
     * The search box keeps its documented exception: Down and Up out of it are
     * how the keyboard reaches the tiles at all.
     */
    const pane = await browsing();
    const gear = pane.querySelector<HTMLElement>('[data-action="gear"]') as HTMLElement;
    gear.focus();
    for (const key of ["ArrowDown", "ArrowUp", "ArrowLeft", "ArrowRight"]) {
      const event = new KeyboardEvent("keydown", { key, bubbles: true, cancelable: true });
      gear.dispatchEvent(event);
      await settle();
      expect(event.defaultPrevented, `${key} on the gear was taken from the page`).toBe(false);
      expect(
        (document.activeElement as HTMLElement | null)?.dataset["action"],
        `${key} on the gear threw the focus onto a tile`,
      ).toBe("gear");
    }
  });

  it("still lets Down out of the search box onto the tiles", async () => {
    // The pair, and the reason the fix names two keys rather than "in the
    // search box, do nothing": `arrowTo`'s docstring justifies exactly this,
    // and it is how the keyboard reaches the tiles at all.
    const pane = await browsing();
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    box.focus();
    box.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowDown", bubbles: true, cancelable: true }));
    await settle();
    expect(document.activeElement, "Down no longer reaches the tiles").not.toBe(box);
    expect((document.activeElement as HTMLElement | null)?.dataset["action"]).toBe("tile");
  });

  it("puts the focus back on the SETTINGS LINE, not the gear at the top of the pane", async () => {
    /**
     * The gear is drawn twice — the ⚙ button above the list and the settings
     * line in the footer — and both carry `data-action="gear"` and nothing
     * else. `focusKey` built its selector from the three data attributes
     * alone, so the restore after the redraw took the FIRST match: a keyboard
     * user pressing the footer line was thrown to the top of the pane, past
     * the search box, the chips and the whole list, and the next Tab carried
     * on from there.
     */
    const pane = await browsing();
    const gears = [...pane.querySelectorAll<HTMLElement>('[data-action="gear"]')];
    expect(gears.length, "only one gear on screen, so the case proves nothing").toBeGreaterThan(1);
    const footer = gears[gears.length - 1] as HTMLElement;
    footer.focus();
    footer.click();
    await settle();

    const after = [...pane.querySelectorAll<HTMLElement>('[data-action="gear"]')];
    expect(document.activeElement, "the focus went to the gear at the top").toBe(after[after.length - 1]);
  });

  it("puts the focus back on the gear control that opened the panel, when Escape shuts it", async () => {
    /**
     * The third of the three dismissed surfaces, and the one that shipped with
     * no case at all: the menu's return was held and the removal question's
     * was, and the gear's was not.
     *
     * It is the hardest of the three, because the gear is drawn TWICE — the ⚙
     * above the list and the settings line in the footer — and both carry
     * `data-action="gear"` and nothing else. Returning to "a gear" is not
     * enough: a user who opened the panel from the footer and pressed Escape
     * must land back in the footer, not at the top of the pane past the search
     * box, the chips and the whole list. `focusKey`'s position suffix is what
     * tells the two apart, and this is what holds that it is being used.
     */
    const pane = await browsing();
    const gears = () => [...pane.querySelectorAll<HTMLElement>('[data-action="gear"]')];
    expect(gears().length, "only one gear on screen, so the case proves nothing").toBeGreaterThan(1);

    // From the FOOTER line.
    const footer = gears()[gears().length - 1] as HTMLElement;
    footer.focus();
    footer.click();
    await settle();
    expect(pane.querySelector(".gear-panel"), "the panel did not open").not.toBeNull();
    // Into the panel, which is where a keyboard user goes next and which is
    // what the redraw removes.
    const choice = pane.querySelector<HTMLElement>(".gear-panel [data-action]") as HTMLElement;
    choice.focus();
    expect(document.activeElement, "the panel took no focus, so there is nothing to lose").toBe(choice);

    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await settle();
    expect(pane.querySelector(".gear-panel"), "Escape did not shut the panel").toBeNull();
    const back = document.activeElement as HTMLElement | null;
    expect(back?.dataset["action"], "Escape out of the gear dropped the focus").toBe("gear");
    expect(back, "it went back to the ⚙ at the top, not the line that opened it").toBe(gears()[gears().length - 1]);
  });

  it("keeps the focus on a tile that has just taken it", async () => {
    const pane = await browsing();
    const first = pane.querySelector<HTMLElement>('[data-action="tile"]')!;
    const id = first.dataset["id"];
    first.focus();
    await settle();
    expect(focused(), "the redraw threw the focus on the floor").toBe(id);
  });

  it("moves to the next tile on an arrow, and stays there", async () => {
    const pane = await browsing();
    const tiles = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')];
    expect(tiles.length, "more than one tile, or this case proves nothing").toBeGreaterThan(1);
    const second = tiles[1]!.dataset["id"];
    tiles[0]!.focus();
    await settle();
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "ArrowRight", bubbles: true }));
    await settle();
    expect(focused(), "the arrow moved the focus and the redraw kept it").toBe(second);
  });
});

describe("a host that raises after the work landed", () => {
  /**
   * `CLAUDE.md`, twice: **a call can raise and still have done the work**, and
   * **the deck DELTA is the evidence, never the absence of an error**. The
   * second sentence is the one that gets quoted; this is the first one, and
   * the pane read the raise instead of the delta in three places.
   */
  async function insertOnce(id = "one-box"): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    host.held = 1;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    (pane.querySelector(`[data-action="tile"][data-id="${id}"]`) as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    // To the END of the insert. The splice is the third of its awaits, and the
    // `keep()` that writes the deck's bucket is the last — a helper that
    // returns between them leaves that write for whatever case runs next.
    await idle(pane);
    return pane;
  }

  it("does not tell the user to delete a slide the removal already took", async () => {
    // The removal raises and the count says the deck came back to its old
    // size, which means it landed. Telling the user to delete slide 1 by hand
    // here is telling them to delete the slide the element is now ON.
    host.refuseRemoval = true;
    const pane = await insertOnce();
    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "the count says the copy went").not.toContain("by hand");
    expect(host.removed, "and the removal really was attempted").toContain(0);
  });

  it("does not say REFUSED, or keep a stale Undo, when the insert may have landed", async () => {
    /**
     * The count read straight after `insertSlidesFromBase64` can fail — it is
     * `withTimeout`, which rejects on the budget as readily as on a host
     * raise, and `timeout.ts` records this host taking 40 s for a 40 KB read
     * on a session that had been through a timeout reload.
     *
     * Two things were then wrong at once. The pane said "The insert was
     * refused" with `byHand: false` — nothing changed, nothing to put right —
     * while the rebuilt slide may be in the deck with the original still
     * beside it. And the Undo left armed still described the PREVIOUS insert,
     * so pressing it would put a slide back against a deck this code has
     * already admitted it cannot measure.
     */
    const pane = await insertOnce();
    expect(pane.querySelector('[data-action="undo"]'), "the first insert armed an undo").not.toBeNull();

    host.countRaises = true;
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the second insert to answer", () =>
      (pane.querySelector(".outcome")?.textContent ?? "").includes("did not confirm"),
    );
    await settle();
    await idle(pane);
    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "a call that may have landed was not refused").not.toContain("refused");
    expect(pane.querySelector('[data-action="undo"]'), "the stale undo is disarmed").toBeNull();
    // `docs/DESIGN.md` section 9: "A live region announces every outcome." The
    // success path announced and this one did not — so the one failure where
    // the deck may be holding a slide too many was the one a screen reader was
    // told nothing about.
    expect(document.getElementById("announcer")?.textContent, "the failure was never announced").toBe(outcome);
  });

  it("still calls it refused when nothing was ever asked of the host", async () => {
    // The pair, and the half that must NOT change: a failure before
    // `insertSlidesFromBase64` — the markup fetch, the deck read, the splice —
    // leaves the deck alone, so "refused" is honest and an undo armed by an
    // earlier insert still describes the deck and has to survive.
    const pane = await insertOnce();
    expect(pane.querySelector('[data-action="undo"]')).not.toBeNull();

    // The deck read is the first await of the next insert, and it rejects with
    // no deck to read.
    deckBase64 = undefined;
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the second insert to answer", () =>
      (pane.querySelector(".outcome")?.textContent ?? "").includes("refused"),
    );
    await idle(pane);
    expect(pane.querySelector('[data-action="undo"]'), "the earlier insert is still undoable").not.toBeNull();
  });

  it("still says so when the copy really is still there", async () => {
    // The pair. `refuseAt` makes `countReaching` answer the deck's own size
    // rather than the one asked for, so the second read finds `before + 1` and
    // the copy genuinely did not go.
    host.refuseRemoval = true;
    host.missCountAt = 2;
    const pane = await insertOnce();
    expect(pane.querySelector(".outcome")?.textContent ?? "").toContain("by hand");
  });
});

describe("what the insert target means for a PART", () => {
  /**
   * `docs/DESIGN.md` section 5: "A part ignores the insert target: it always
   * lands on the slide the user is on", and section 7 again: "A part offers
   * nothing. A stamp or a marker ignores the insert target".
   *
   * `offersOtherTarget` in `src/pane/steps.ts` keeps that rule for the
   * right-click menu — it answers false for anything that is not a whole slide
   * — and the GEAR was never held to it. So the menu obeyed the record and the
   * setting did not, which is the half a user actually leaves switched on.
   *
   * What it costs is not cosmetic. "As a new slide" makes the splice BLANK the
   * clone, so a stamp set that way lands alone on an empty slide wedged after
   * the user's, the user's own slide keeps nothing, and the footer reports
   * plain success — while the preview card has just promised the element would
   * land on the shape they have selected.
   */
  async function paneWithTargetNew(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    (pane.querySelector('[data-action="target"][data-value="new"]') as HTMLElement).click();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    return pane;
  }

  it("splices a part ONTO the slide even with the gear set to a new slide", async () => {
    const pane = await paneWithTargetNew();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="markeringer-1"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await settle();
    expect(
      spliced.map((s) => s.target),
      "a part ignores the insert target",
    ).toEqual(["onto"]);
  });

  it("still honours the gear for a whole-slide element, which is what it is for", async () => {
    // The pair, so "a part ignores the target" cannot quietly become "nothing
    // reads the target".
    const pane = await paneWithTargetNew();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await settle();
    expect(spliced.map((s) => s.target)).toEqual(["new"]);
  });
});

describe("what the pane remembers, and where", () => {
  /**
   * `docs/DESIGN.md` section 4. Two buckets: favourites and the first-run flag
   * per machine, everything about how you were reading the library per DECK.
   * Driven through the real `localStorage` jsdom gives, because what is under
   * test is which key each half lands under.
   */
  const A = "https://contoso-my.sharepoint.com/personal/me/Documents/Q4.pptx";
  const B = "https://contoso-my.sharepoint.com/personal/me/Documents/Q3.pptx";

  /** Open the pane on a deck and answer what the search box came back holding. */
  async function reopen(url: string | undefined): Promise<{ pane: HTMLElement; query: string }> {
    detachPanes();
    host.url = url;
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    // Waited for, not assumed. `render` draws the search box only inside
    // `if (step === "browse" && state.library)`, so a pane whose library has
    // not arrived has no box at all — and the `?? ""` this replaces reported
    // that as a deck with an empty search. One `setTimeout(0)` is enough for
    // the boot chain on an idle machine and not on a busy one, which is why
    // the storage cases failed about one full-suite run in five while the same
    // file alone passed ten times running.
    //
    // Measured 2026-09-22: at the moment of failure localStorage already held
    // `{"query":"boxes"}` under this deck's own key. Nothing was lost and
    // nothing was overwritten; the read answered for a box that was not there.
    await waitFor("the pane to draw its search box", () => pane.querySelector('[data-action="search"]') !== null);
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    return { pane, query: box.value };
  }

  /** Type into the open pane's search box. */
  async function search(pane: HTMLElement, query: string): Promise<void> {
    const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
    box.value = query;
    box.dispatchEvent(new Event("input", { bubbles: true }));
    await settle();
  }

  it("gives each deck its own search back, and gives a new deck none", async () => {
    // Section 4 asks for the search back, which nothing did before 2026-09-12.
    await search((await reopen(A)).pane, "boxes");
    expect((await reopen(A)).query).toBe("boxes");
    // A different deck is a different question, so it opens with a clear box.
    expect((await reopen(B)).query).toBe("");
    await search((await reopen(B)).pane, "stamp");
    // And neither has taken the other's.
    expect((await reopen(A)).query).toBe("boxes");
    expect((await reopen(B)).query).toBe("stamp");
  });

  it("forgets a search that was cleared, rather than bringing it back", async () => {
    /**
     * Every keystroke that FILLED the box called `keep`; neither path that
     * empties it did. So the deck's bucket kept the old query, and the next
     * open restored a search the user had explicitly cleared.
     *
     * `docs/DESIGN.md` section 4 asks for the search back — it does not ask for
     * a search the user got rid of back.
     */
    await search((await reopen(A)).pane, "boxes");
    expect((await reopen(A)).query, "the search was remembered").toBe("boxes");

    await reopen(A);
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await settle();
    expect((await reopen(A)).query, "a search cleared with Escape does not come back").toBe("");
  });

  it("gives each deck its own tags back", async () => {
    detachPanes();
    host.url = A;
    indexMode = "ok";
    let pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="tag"]') as HTMLElement).click();
    await settle();
    const picked = (p: HTMLElement): number => p.querySelectorAll('[data-action="tag"][aria-pressed="true"]').length;
    expect(picked(pane)).toBe(1);

    detachPanes();
    host.url = B;
    pane = await openPane();
    await settle();
    expect(picked(pane)).toBe(0);

    detachPanes();
    host.url = A;
    pane = await openPane();
    await settle();
    expect(picked(pane)).toBe(1);
  });

  it("keeps one deck's open categories out of another's", async () => {
    detachPanes();
    host.url = A;
    indexMode = "ok";
    let pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="open-all"]') as HTMLElement).click();
    await settle();

    // A different deck gets its OWN state, whatever the first one did — which
    // since 2026-09-16 means the first-visit default rather than nothing open.
    // The number is what matters: one, not the two the first deck was left on.
    detachPanes();
    host.url = B;
    pane = await openPane();
    await settle();
    const openIn = (p: HTMLElement): number =>
      [...p.querySelectorAll('[data-action="category"]')].filter((h) => h.getAttribute("aria-expanded") === "true")
        .length;
    expect(openIn(pane)).toBe(1);

    // And the first deck still has its own.
    detachPanes();
    host.url = A;
    pane = await openPane();
    await settle();
    expect(openIn(pane)).toBe(2);
  });

  it("keeps favourites and the first-run flag per machine, across decks", async () => {
    detachPanes();
    host.url = A;
    indexMode = "ok";
    let pane = await openPane();
    await settle();
    // Dismiss the coach marks and star one element, both on deck A.
    (pane.querySelector('[data-action="coached"]') as HTMLElement).click();
    await settle();
    showFirstCategory(pane);
    (pane.querySelector('[data-action="star"]') as HTMLElement).click();
    await settle();

    detachPanes();
    host.url = B;
    pane = await openPane();
    await settle();
    // A statement about the library and about the person, not about a deck.
    expect(pane.querySelector(".coach")).toBeNull();
    expect(pane.textContent).toContain("Favourites");
  });

  it("writes the deck's half under a key of its own, and never the URL", async () => {
    host.url = A;
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="open-all"]') as HTMLElement).click();
    await settle();
    const keys = Object.keys(localStorage);
    expect(keys).toContain("ssf-slide-elements");
    const deckKeys = keys.filter((k) => k !== "ssf-slide-elements");
    expect(deckKeys).toHaveLength(1);
    // A SharePoint path can name a client, a project or a person.
    expect(deckKeys[0]).toMatch(/^ssf-slide-elements:[0-9a-f]{8}$/);
    expect(localStorage.getItem(deckKeys[0] ?? "")).not.toContain("sharepoint");
    // The per-machine half holds no browsing state, and the deck's holds no
    // favourites: the split is real rather than two copies of everything.
    const machine = JSON.parse(localStorage.getItem("ssf-slide-elements") ?? "{}") as Record<string, unknown>;
    expect(Object.keys(machine).sort()).toEqual(["coached", "favourites"]);
    const deck = JSON.parse(localStorage.getItem(deckKeys[0] ?? "") ?? "{}") as { open?: string[] };
    expect(deck.open?.sort()).toEqual(["boxes", "stamps"]);
  });

  it("falls back to the one bucket when the host will not name a deck, and still remembers", async () => {
    // An unsaved deck. Everything in one place rather than nothing remembered.
    detachPanes();
    host.url = undefined;
    indexMode = "ok";
    let pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="open-all"]') as HTMLElement).click();
    await settle();
    expect(Object.keys(localStorage)).toEqual(["ssf-slide-elements"]);

    detachPanes();
    pane = await openPane();
    await settle();
    expect(
      [...pane.querySelectorAll('[data-action="category"]')].filter((h) => h.getAttribute("aria-expanded") === "true")
        .length,
    ).toBe(2);
  });
});

describe("where the list was left", () => {
  /**
   * `docs/DESIGN.md` section 4's last line. jsdom has no layout, so nothing
   * here measures a real scroll — what it holds is the WIRING: that the offset
   * is written under the deck's own key, that it is put back once when there
   * are tiles to put it back into, and that it is not put back over a scroll
   * the user has already made.
   *
   * Real timers, not fake ones. The pane's write trails a scroll by 250 ms, and
   * `settle()` above is a `setTimeout(0)` — under `vi.useFakeTimers` it never
   * resolves and every case here hangs, which is how the first version of this
   * describe behaved. Waiting 300 ms four times is the cheaper of the two.
   */
  const A = "https://contoso-my.sharepoint.com/personal/me/Documents/Q4.pptx";
  const B = "https://contoso-my.sharepoint.com/personal/me/Documents/Q3.pptx";

  const written = (): Promise<void> => new Promise((resolve) => setTimeout(resolve, 300));

  /** Pretend the document is scrolled to `y`, and tell the pane about it. */
  function scrollTo(y: number): void {
    Object.defineProperty(window, "scrollY", { value: y, configurable: true });
    window.dispatchEvent(new Event("scroll"));
  }

  /** Open the pane on a deck and open a category, so there are tiles. */
  async function opened(url: string | undefined): Promise<HTMLElement> {
    detachPanes();
    host.url = url;
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    await settle();
    return pane;
  }

  /** Record every `window.scrollTo` while `run` is going, then put it back. */
  async function scrolls(run: () => Promise<void>): Promise<number[]> {
    const put: number[] = [];
    // `window.scrollTo` bound back through the window, not held as a bare
    // reference: jsdom's own implementation reads `this`.
    const real = window.scrollTo.bind(window);
    window.scrollTo = ((_x: number, y: number): void => {
      put.push(y);
    }) as typeof window.scrollTo;
    try {
      await run();
    } finally {
      window.scrollTo = real;
    }
    return put;
  }

  /**
   * Leave deck A scrolled to 640, written through, with NO category open.
   *
   * The open categories are remembered too, so opening one here would mean the
   * reopen below draws tiles on its very first pass — and the case that matters
   * is the one where the restore has to wait for them.
   */
  /**
   * Deck A, scrolled to 640 and written back.
   *
   * `closed` shuts the category the pane opens on a deck it has never seen, so
   * the deck is remembered with nothing open. That is what gives the NEXT open
   * a browse draw with no tiles in it — the window before the offset can go
   * back, which one of the cases below is entirely about.
   */
  async function leftAt640(options: { closed?: boolean } = {}): Promise<void> {
    detachPanes();
    host.url = A;
    indexMode = "ok";
    const pane = await openPane();
    await settle();
    if (options.closed === true) {
      const head = pane.querySelector<HTMLElement>('[data-action="category"]');
      if (head?.getAttribute("aria-expanded") === "true") head.click();
      await settle();
    }
    scrollTo(640);
    await written();
  }

  /** What the deck's own bucket holds, whatever its hashed key is. */
  function deckBucket(): { scroll?: number } {
    const key = Object.keys(localStorage).find((k) => k !== "ssf-slide-elements");
    return JSON.parse(localStorage.getItem(key ?? "") ?? "{}") as { scroll?: number };
  }

  it("writes the offset into the deck's own bucket, after it stops moving", async () => {
    await opened(A);
    Object.defineProperty(window, "scrollY", { value: 640, configurable: true });
    window.dispatchEvent(new Event("scroll"));
    // Nothing yet: a scroll fires tens of times a second and `keep` is a
    // `setItem`, so the write trails.
    expect(deckBucket()).not.toHaveProperty("scroll");
    await written();
    expect(deckBucket().scroll).toBe(640);
  });

  it("puts it back on the next open, once there are tiles to put it back into, and only once", async () => {
    await leftAt640();
    const put = await scrolls(async () => {
      detachPanes();
      host.url = A;
      indexMode = "ok";
      const pane = await openPane();
      await settle();
      // Tiles are on the FIRST browse draw now: this deck was left with a
      // category open, so the restore has something to put the offset into
      // straight away. It used to have to wait for a click, and the rule it is
      // holding is the same either way — put it back once there are tiles, and
      // put it back once.
      expect(pane.querySelector('[data-action="tile"]')).not.toBeNull();
      showFirstCategory(pane);
      await settle();
      // And not again on every draw after it: re-scrolling the user to where
      // they were an hour ago is the pane fighting them.
      (pane.querySelector('[data-action="search"]') as HTMLInputElement).dispatchEvent(
        new Event("input", { bubbles: true }),
      );
      await settle();
    });
    expect(put).toEqual([640]);
  });

  it("does not put it back over a scroll the user has already made", async () => {
    await leftAt640({ closed: true });
    const put = await scrolls(async () => {
      detachPanes();
      host.url = A;
      indexMode = "ok";
      const pane = await openPane();
      await settle();
      // Everything shut, which is how this deck was left — so the first browse
      // draw has no tiles and the restore has nothing to put the offset into
      // yet. That is the window this rule defends, and since 2026-09-16 it is
      // reached by a deck whose user closed the categories rather than by every
      // deck: a deck left with one open gets its offset back on the first draw,
      // before anybody could have scrolled.
      expect(pane.querySelector('[data-action="tile"]')).toBeNull();
      // The user gets there first.
      scrollTo(20);
      showFirstCategory(pane);
      await settle();
    });
    expect(put).toEqual([]);
  });

  it("keeps each deck's place separate, and offers none for a deck never scrolled", async () => {
    await leftAt640();
    const put = await scrolls(async () => {
      await opened(B);
    });
    expect(put).toEqual([]);
  });
});

describe("moving the last insert to a new slide", () => {
  /**
   * A pane that has just finished an insert onto slide 1.
   *
   * Unlike the cases above, this one lets the insert RUN OUT: `host.current`
   * names the slide, so the pane gets past the refusal every other case in this
   * file stops at, and ends with a footer. `held` is what the stubbed splice
   * reports the destination already carried, which is the whole of the pane's
   * decision (`docs/DESIGN.md` section 6).
   */
  async function inserted(held: number, id = "one-box"): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    host.held = held;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    (pane.querySelector(`[data-tile="${id}"], [data-action="tile"]`) as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await settle();
    return pane;
  }

  it("offers the move only when the slide already held something", async () => {
    expect((await inserted(1)).querySelector('[data-action="move"]')).not.toBeNull();
    expect((await inserted(0)).querySelector('[data-action="move"]')).toBeNull();
  });

  it("takes the insert back and makes it again as a new slide", async () => {
    const pane = await inserted(1);
    expect(spliced.map((s) => s.target)).toEqual(["onto"]);
    pane.querySelector<HTMLElement>('[data-action="move"]')?.click();
    await waitFor("the move to ask for a second splice", () => spliced.length >= 2);
    await settle();
    // The second splice is the same element with the other target — an undo
    // and a fresh insert, not a second copy beside the first.
    expect(spliced.map((s) => s.target)).toEqual(["onto", "new"]);
    // And the undo really ran: a positional delete happened between the two.
    expect(host.removed.length).toBeGreaterThan(1);
  });

  it("stops at the undo when the undo does not work, rather than inserting a second copy", async () => {
    // The one outcome a user asking to MOVE something cannot have meant.
    //
    // The undo has to actually fail for this to be about anything, and a host
    // RAISE is not that: `undo`'s removal half reads the deck's size after the
    // delete, so a delete that raised and landed is a delete that worked. The
    // count is what has to miss. `missCountAt` is the undo's own removal read:
    // the insert this case starts from spends two, and the undo's insert half
    // spends the third.
    const pane = await inserted(1);
    const before = spliced.length;
    host.refuseRemoval = true;
    host.missCountAt = host.countCalls + 2;
    pane.querySelector<HTMLElement>('[data-action="move"]')?.click();
    await settle();
    await settle();
    expect(spliced.length).toBe(before);
    // "did not finish" rather than "did not work": this case fails AFTER the
    // restoring insert landed, so the deck holds the original and the rebuilt
    // slide both, and a sentence implying nothing happened would be untrue.
    // The "did not work" wording is still there for a failure before the host
    // was asked, which the case below holds.
    expect(pane.querySelector(".outcome")?.textContent).toContain("Undo did not finish");
  });

  it("disarms Undo when the undo itself failed after putting the slide back", async () => {
    /**
     * The sibling of `insert()`'s catch, and it was not fixed with it.
     *
     * `undo()` puts the user's original slide back FIRST and takes the rebuilt
     * one away second. If the first half lands and the second does not, the
     * deck holds both — and the catch said only "Undo did not work", left
     * `undoable` set and left `state.undo` at 1. So the button was still on
     * screen, still armed, over a deck that had already changed.
     *
     * Pressing it again re-runs the whole plan against that deck: the original
     * goes in a SECOND time, the rebuilt slide comes out, the counts agree, and
     * the pane reports "Undone." The user is left with two copies of their own
     * slide, the element gone, and a success message.
     *
     * `insert()`'s own catch already carries the rule — after the host has been
     * asked, the undo no longer describes the deck and is disarmed rather than
     * left to act on it.
     */
    const pane = await inserted(1);
    expect(pane.querySelector('[data-action="undo"]'), "the insert armed an undo").not.toBeNull();

    host.refuseRemoval = true;
    host.missCountAt = host.countCalls + 2;
    pane.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    await waitFor("the undo to report", () =>
      (pane.querySelector(".outcome")?.textContent ?? "").includes("Undo did not finish"),
    );
    await idle(pane);

    const said = pane.querySelector(".outcome")?.textContent ?? "";
    expect(said, "and it names where to look, rather than implying nothing happened").toContain("Check the deck");
    expect(
      pane.querySelector('[data-action="undo"]'),
      "Undo stayed armed over a deck the undo had already changed",
    ).toBeNull();
  });

  it("keeps Undo armed when the undo failed before the host was asked", async () => {
    // The pair, and the half that must NOT change. `slideIdAt` answering
    // undefined stops `undo` before `insertSlidesFromBase64`, so the deck is
    // untouched and the entry still describes it exactly.
    const pane = await inserted(1);
    host.namesSlides = false;
    pane.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    await waitFor("the undo to report", () =>
      (pane.querySelector(".outcome")?.textContent ?? "").includes("Undo did not work"),
    );
    await idle(pane);
    expect(
      pane.querySelector('[data-action="undo"]'),
      "nothing was asked of the host, so the undo still describes the deck",
    ).not.toBeNull();
  });

  it("finishes the move when the delete raised but the deck's own size says it worked", async () => {
    /**
     * The pair, and the case the rule above used to swallow. `CLAUDE.md`: a
     * call can raise and still have done the work, and the delta is the
     * evidence. `undo`'s INSERT half already worked that way — the count
     * decides and the raise only supplies the message — and its removal half
     * tested the raise first, so a delete that raised and landed threw over a
     * correctly restored deck.
     *
     * What that cost is worse than a wrong sentence: "Move to a new slide"
     * runs this undo and then inserts again, so it stopped after the undo and
     * the element the user asked to MOVE was gone from the deck altogether,
     * under a message saying the undo had failed.
     */
    const pane = await inserted(1);
    const before = spliced.length;
    host.refuseRemoval = true;
    pane.querySelector<HTMLElement>('[data-action="move"]')?.click();
    // Waited out to the END of the second insert, not just to the splice it
    // asks for. The insert writes the deck's bucket when it finishes, and a
    // case that returns while it is still running leaves that write to land in
    // the NEXT case — which is how this file's own storage cases started
    // failing one run in four.
    await waitFor("the move to ask for its second splice", () => spliced.length > before);
    await idle(pane);
    expect(spliced.map((s) => s.target)).toEqual(["onto", "new"]);
  });

  it("withdraws the offer once the insert has simply been undone", async () => {
    // The offer goes because the history it needs went, which is `footerOf`'s
    // `undo > 0` — nothing clears `moveable`, deliberately. This is the
    // end-to-end half of the steps case that says the same thing.
    const pane = await inserted(1);
    pane.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    await waitFor("the undo to reach a positional delete", () => host.removed.length >= 2);
    await settle();
    expect(pane.querySelector('[data-action="move"]')).toBeNull();
  });
});

describe("an Undo after the deck has changed", () => {
  /**
   * Nothing disarms the pane's Undo when the user edits the deck, and its plan
   * is positions read at the insert. Until 2026-09-24 the count checks inside
   * the undo started from a count read at the PRESS, so an undo pressed after
   * PowerPoint's own Ctrl+Z — which the manual recommends — deleted whatever
   * sat where the insert had put its slide, which by then was one of the
   * user's own, and reported "Undone.". Derived from the code; no host round
   * has run it.
   */
  async function insertedAsNew(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    (pane.querySelector('[data-action="target"][data-value="new"]') as HTMLElement).click();
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="tile"][data-id="one-box"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await idle(pane);
    expect(pane.querySelector('[data-action="undo"]'), "the insert armed an undo").not.toBeNull();
    return pane;
  }

  /** An "onto this slide" insert on a slide that already held something, so the move is offered. */
  async function insertedOnto(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    host.held = 1;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    (pane.querySelector('[data-tile="one-box"], [data-action="tile"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await idle(pane);
    return pane;
  }

  async function pressUndo(pane: HTMLElement): Promise<string> {
    pane.querySelector<HTMLElement>('[data-action="undo"]')?.click();
    await waitFor(
      "the undo to report",
      () =>
        pane.querySelector(".outcome")?.textContent?.includes("Undo") ||
        pane.querySelector(".outcome")?.textContent?.includes("changed"),
    );
    await idle(pane);
    return pane.querySelector(".outcome")?.textContent ?? "";
  }

  it("takes a new slide back as before when nothing has changed", async () => {
    // The regression half: the check must not refuse the undo it exists to
    // protect. The insert left 4 slides and the press finds 4.
    const pane = await insertedAsNew();
    const removedBefore = host.removed.length;
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore), "the new slide, one after the one the user was on").toEqual([1]);
  });

  it("deletes nothing after Ctrl+Z has already taken the new slide back", async () => {
    const pane = await insertedAsNew();
    const removedBefore = host.removed.length;
    host.grown -= 1; // PowerPoint's own Ctrl+Z, which the pane cannot see
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore), "the undo deleted the user's next slide").toEqual([]);
    expect(said).toContain("has changed since the insert");
    expect(said).toContain("3 slides where the insert left 4");
    expect(said).not.toContain("Undone");
    expect(
      pane.querySelector('[data-action="undo"]'),
      "the undo stayed armed over a deck it no longer describes",
    ).toBeNull();
  });

  it("asks nothing of the host for an onto-this-slide undo once a slide has been added", async () => {
    const pane = await insertedOnto();
    const cyclesBefore = host.cycles;
    const removedBefore = host.removed.length;
    host.grown += 1; // the user added a slide
    const said = await pressUndo(pane);
    expect(host.cycles, "the original was put back into a deck that had moved").toBe(cyclesBefore);
    expect(host.removed.slice(removedBefore)).toEqual([]);
    expect(said).toContain("has changed since the insert");
  });

  it("does nothing once Ctrl+Z pressed twice has already put the user's slide back", async () => {
    // The manual's own sequence for an "onto this slide" insert. After it the
    // deck is the size the insert left, so the count check passes — and the
    // undo put the pre-insert snapshot back beside the user's slide and deleted
    // the slide itself, edits and all, under "Undone.". The user's slide is
    // known by its id from before the insert, and it is back at that index.
    const pane = await insertedOnto();
    const cyclesBefore = host.cycles;
    const removedBefore = host.removed.length;
    const ids = [...deckIds()];
    ids[0] = "256"; // Ctrl+Z twice: the user's own slide is back where it was
    host.ids = ids;
    const said = await pressUndo(pane);
    expect(host.cycles, "a snapshot went back in beside the user's own slide").toBe(cyclesBefore);
    expect(host.removed.slice(removedBefore), "the user's own slide was deleted").toEqual([]);
    expect(said).toContain("slide 1 is already back");
    expect(said).not.toContain("Undone");
  });

  it("drops what it showed about the deck, which the refusal says has changed", async () => {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    host.held = 1;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="used"]') as HTMLElement).click();
    await waitFor('"Used in this deck" to answer', () => pane.querySelector(".used-head"));
    showFirstCategory(pane);
    (pane.querySelector('[data-tile="one-box"], [data-action="tile"]') as HTMLElement).click();
    await waitFor("the splice to be asked for", () => spliced.length > 0);
    await idle(pane);
    expect(pane.querySelector(".used-head"), "the section was answered before the undo").not.toBeNull();
    host.grown += 1;
    await pressUndo(pane);
    expect(pane.querySelector(".used-head"), "the pane went on describing a deck it knows has changed").toBeNull();
    expect(pane.querySelector('[data-action="used"]'), "and offered to read it again").not.toBeNull();
  });

  it("stops a move at the refusal, rather than inserting a second copy", async () => {
    // "Move to a new slide" is this undo followed by a second insert. The undo
    // refusing must stop the move, or the element goes in again beside the
    // copy the undo left standing.
    const pane = await insertedOnto();
    host.grown += 1;
    pane.querySelector<HTMLElement>('[data-action="move"]')?.click();
    // Either the refusal, or the second splice a broken guard lets through —
    // so a broken guard fails on the assertion below, not on a timeout.
    await waitFor(
      "the move to refuse or to splice again",
      () => pane.querySelector(".outcome")?.textContent?.includes("changed") || spliced.length > 1,
    );
    await idle(pane);
    expect(
      spliced.map((s) => s.target),
      "the move inserted again after a refused undo",
    ).toEqual(["onto"]);
  });

  /**
   * The drag, which is what the count check cannot see.
   *
   * `undoRefusal` reads the deck's SIZE, and reordering the thumbnail strip
   * changes no size: every case below leaves the count exactly where the
   * insert left it, so nothing before `undoAim` has anything to object to.
   * Without it the undo aims at the position the insert recorded, and deletes
   * whatever the user has since dragged into that slot — their own slide,
   * under "Undone.".
   *
   * `docs/BACKLOG.md` names probe question 8 as this check's precondition, and
   * it was answered yes on both hosts on 2026-09-24: the listing carries the
   * creation id the engine wrote, straight away and still later.
   */
  it("refuses when the slide it inserted has been dragged, and deletes nothing", async () => {
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    const cyclesBefore = host.cycles;
    // The deck as a host that marks its ids answers it: three slides, and the
    // rebuilt one at index 0 where the insert left it.
    markIds(3, 0);
    // The user drags it to the end. THE COUNT IS UNCHANGED.
    moveSlide(0, 2);
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore), "the undo deleted whatever was dragged into slide 1").toEqual([]);
    expect(host.cycles, "and put a snapshot back beside it first").toBe(cyclesBefore);
    expect(said).toContain("reordered since the insert");
    expect(said).toContain("now slide 3");
    expect(said).toContain("insert left it at slide 1");
    expect(said).toContain("Nothing was changed");
    expect(said).not.toContain("Undone");
  });

  it("takes the insert back as before when the marked deck says nothing moved", async () => {
    // The regression half: the check must not refuse the undo it exists to
    // protect, on the one host shape it can actually decide about.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    markIds(3, 0);
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore), "the rebuilt slide, where the insert left it").toEqual([0]);
  });

  it("refuses when the slide it inserted is gone and another has taken its place", async () => {
    // The count moved and moved BACK, which `docs/BACKLOG.md` lists as still
    // open after the count check shipped: the user deletes the rebuilt slide
    // and adds one of their own, and the size agrees again. The creation id
    // does not.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    host.ids = ["400#7", "301#9001", "302#9002"];
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore), "the undo deleted the user's new slide").toEqual([]);
    expect(said).toContain("no longer in the deck");
    expect(said).toContain("Nothing was changed");
    expect(said).not.toContain("Undone");
  });

  it("says the user's own slide is already back, rather than that the inserted one is gone", async () => {
    // The sequence `docs/MANUAL.md` tells the user to perform, measured on
    // Windows on 2026-09-24: an "onto this slide" insert, then PowerPoint's own
    // Ctrl+Z TWICE. After it the rebuilt slide really is gone AND the user's
    // own slide really is back, so `undoAim` and `undoAlreadyReverted` are both
    // true — and the user gets told the one that answers their question.
    //
    // Both sentences refuse and neither deletes, so this is not about safety.
    // It is about the likeliest refusal a real user will ever meet saying
    // something useful.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    // The rebuilt slide is GONE from the listing, and the user's own slide
    // ("256", which `insertedOnto` gave it) is back where the copy stood.
    host.ids = ["256", "301#9001", "302#9002"];
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore), "nothing may be deleted either way").toEqual([]);
    expect(said).toContain("slide 1 is already back");
    expect(said).not.toContain("no longer in the deck");
    expect(said).not.toContain("Undone");
  });

  it("still says the inserted slide is gone when the user's own slide is NOT back", async () => {
    // The other half, so the case above cannot be passed by always preferring
    // one sentence: the rebuilt slide is gone and nothing of the user's has
    // returned to that position.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    host.ids = ["400#7", "301#9001", "302#9002"];
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore)).toEqual([]);
    expect(said).toContain("no longer in the deck");
    expect(said).not.toContain("already back");
  });

  it("refuses when the deck holds the slide it inserted twice", async () => {
    // A duplicated slide. Both hosts answered a creation id UNIQUE in the
    // listing, so this is a premise failing — and a premise that fails must
    // refuse rather than pick a copy.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    host.ids = [`300#${host.creationId}`, `301#${host.creationId}`, "302#9002"];
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore)).toEqual([]);
    expect(said).toContain("more than once");
    expect(said).toContain("slide 1 and slide 2");
    expect(said).not.toContain("Undone");
  });

  it("takes a new slide back by its creation id, one along from the slide it was added against", async () => {
    // "As a new slide" removes `index + 1`, and that is the slide the engine
    // built — so the check aims at the same place the delete does.
    const pane = await insertedAsNew();
    const removedBefore = host.removed.length;
    markIds(4, 1);
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore)).toEqual([1]);
  });

  it("refuses a new slide's undo when that slide has been dragged away", async () => {
    const pane = await insertedAsNew();
    const removedBefore = host.removed.length;
    markIds(4, 1);
    moveSlide(1, 3);
    const said = await pressUndo(pane);
    expect(host.removed.slice(removedBefore), "the undo deleted the user's own slide").toEqual([]);
    expect(said).toContain("now slide 4");
    expect(said).toContain("insert left it at slide 2");
    expect(said).not.toContain("Undone");
  });

  /**
   * The fallbacks. Each is a host, or a read, that leaves nothing to check
   * with — and each must leave the undo working exactly as it did before this
   * check existed, because refusing would break Undo on hosts nobody has
   * measured (`docs/DESIGN.md` section 15 lists Mac and iPad as assumed).
   */
  it("undoes as before on a host that marks no id with a creation id", async () => {
    // The default fake deck is exactly that host: `s0`, `s1`, … with no `#`.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore)).toEqual([0]);
  });

  it("undoes as before when the listing does not answer inside its budget", async () => {
    // A read that failed is not a deck that changed. Refusing here would trade
    // a hole that opens on a drag for one that opens on a slow read, on the
    // host whose reads are the slow ones.
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    markIds(3, 0);
    host.listsIds = false;
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore)).toEqual([0]);
  });

  it("undoes as before when the insert recorded no creation id at all", async () => {
    // An entry armed before this shipped, and a package whose slide carried
    // none. The listing is asked for nothing, because there is nothing to ask.
    host.creationId = undefined;
    const pane = await insertedOnto();
    const removedBefore = host.removed.length;
    markIds(3, 0);
    const said = await pressUndo(pane);
    expect(said).toContain("Undone");
    expect(host.removed.slice(removedBefore)).toEqual([0]);
  });
});

describe("removing a part from every slide it is on", () => {
  /**
   * A deck with the library's one stamp on the given slides, read by the pane.
   *
   * Built by INSERTING, through the real splice — this describe unmocks it,
   * because what is under test is a sequence of real removals and a stubbed
   * splice would leave nothing to remove.
   *
   * The splice hands back the deck with ONE slide listed — the rebuilt one —
   * and every other slide still in the package but unlisted, which is what
   * `insertSlidesFromBase64` is given. So a second splice of its output had no
   * second slide to aim at, and until 2026-09-23 this fixture could only put
   * the element on one slide: every removal case in the file drove exactly one
   * cycle, and the loop's break, stranded flag and per-cycle id guard were
   * held at a single iteration. `relisted` does to the bytes what the host's
   * insert-then-remove does to the deck — the original list back, with the
   * rebuilt slide standing where the slide it replaced stood — so the next
   * splice sees the whole deck again.
   */
  async function deckWithStampOn(slides: number[]): Promise<string> {
    const { splice: realSplice } =
      await vi.importActual<typeof import("../src/core/splice/splice.js")>("../src/core/splice/splice.js");
    const { Pkg: RealPkg, harvest } =
      await vi.importActual<typeof import("../src/core/index.js")>("../src/core/index.js");
    const names = JSON.parse(readFileSync("template/names.en.json", "utf8")) as Parameters<typeof harvest>[1]["names"];
    const lib = await harvest(await RealPkg.open(new Uint8Array(readFileSync("template/library-16x9.pptx"))), {
      size: "16:9",
      names,
    });
    const el = lib.catalogue.elements.find((e) => e.id === "markeringer-1");
    if (!el) throw new Error("the library has no markeringer-1");
    let deck: string | Uint8Array = await makeDeck([
      { paragraphs: [["First"]] },
      { paragraphs: [["Second"]] },
      { paragraphs: [["Third"]] },
    ]);
    for (const slide of slides) {
      const report = await realSplice({
        deck,
        slide,
        element: {
          id: el.id,
          name: el.name,
          kind: el.kind,
          box: el.box,
          landing: el.landing,
          markup: el.markup,
        },
        options: { target: "onto", group: true, colours: "deck" },
        catalogue: {
          version: "v1",
          carried: lib.catalogue.carried,
          theme: lib.catalogue.theme,
          width: 12192000,
          height: 6858000,
        },
        store: (path: string) => Promise.resolve(lib.parts.get(path)),
      });
      deck = await relisted(deck, report.base64, slide);
    }
    return deck as string;
  }

  /**
   * The spliced package with the deck's own slide list back, the rebuilt slide
   * in place of slide `at`.
   *
   * The splice unlists slides rather than removing them (`keepOnly` in
   * `src/core/splice/listing.ts`), so every original `<p:sldId>` still has its
   * relationship and only needs its entry back.
   */
  async function relisted(before: string | Uint8Array, after: string, at: number): Promise<string> {
    const { Pkg: RealPkg } = await vi.importActual<typeof import("../src/core/index.js")>("../src/core/index.js");
    const entries = (xml: string): string[] => xml.match(/<p:sldId\b[^>]*\/>/g) ?? [];
    const was = entries(await (await RealPkg.open(before)).text("ppt/presentation.xml"));
    const pkg = await RealPkg.open(after);
    const pres = await pkg.text("ppt/presentation.xml");
    const [rebuilt, ...extra] = entries(pres);
    if (rebuilt === undefined || extra.length > 0 || was[at] === undefined) {
      throw new Error(`the splice did not list exactly one slide, or the deck has no slide ${at}`);
    }
    const list = was.map((entry, i) => (i === at ? rebuilt : entry)).join("");
    pkg.setText(
      "ppt/presentation.xml",
      pres.replace(/<p:sldIdLst>[\s\S]*?<\/p:sldIdLst>/, `<p:sldIdLst>${list}</p:sldIdLst>`),
    );
    return pkg.toBase64();
  }

  async function askedToRemove(on: number[] = [0]): Promise<HTMLElement> {
    indexMode = "ok";
    deckBase64 = await deckWithStampOn(on);
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="used"]') as HTMLElement).click();
    await waitFor('"Used in this deck" to list where the part is', () => pane.querySelector(".used-list"));
    // The part's category, so its tile is on screen to carry the button.
    const stamps = [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')].find(
      (c) => c.dataset["key"] === "stamps",
    );
    stamps?.click();
    (pane.querySelector('[data-action="remove"]') as HTMLElement).click();
    return pane;
  }

  it("puts the focus into the question and announces it", async () => {
    /**
     * The one action in the pane that takes content OUT of the user's deck, and
     * that the question itself says cannot be undone — and it opened with focus
     * on `<body>` and said nothing.
     *
     * Opening it sets `state.removing`, and `render` then suppresses the Remove
     * button on EVERY tile while a question is open. So the control the user
     * just pressed is gone by the time `draw` looks for it: `focusKey` names it,
     * `focusedBy` finds no match, and the browser's fallback is `<body>`.
     * Reaching "Remove" meant tabbing from the top of the document, past the
     * search box, the gear, every chip, every jump button and every tile and
     * star before it, for a confirmation opened one keystroke earlier. Nothing
     * announced it either: `set({removing})` set no notice and the confirm is a
     * `<div role="group">`, not a live region.
     */
    const pane = await askedToRemove();
    const ask = pane.querySelector<HTMLElement>('[data-action="remove-ask"]');
    expect(ask, "the question was not drawn").not.toBeNull();
    expect(document.activeElement, "focus was left on the document body").toBe(ask);
    // `#announcer` lives on `document.body`, not inside the pane — see
    // `liveRegion()`. Queried from the pane it comes back null and this case
    // would pass on an empty string, which is the vacuity this round is about.
    const live = document.getElementById("announcer")?.textContent ?? "";
    expect(live, "the question was never announced").toContain("The pane cannot undo this");
  });

  it("says the deck is a slide longer when a cycle stranded its copy", async () => {
    /**
     * The end-to-end half. Breaking the flag at the break site left every case
     * here green, which means nothing reached the sentence — the pure function
     * was held and the path to it was not, and an unheld flag is the same
     * gate-that-cannot-fail this whole round is about.
     *
     * `missCountAt = 2` is the SECOND count read of the first cycle: the one
     * confirming the positional delete. The insert has landed by then, so
     * breaking there leaves the original with the element on it AND an
     * element-free copy beside it — the deck is one slide longer, which is
     * exactly what the old sentence denied.
     */
    host.missCountAt = 2;
    // And the delete did NOT land, which is what stranded means. A disagreeing
    // count alone no longer implies it: the cycle asks whether the slide it
    // aimed at actually went, because the user changing the deck produces the
    // same disagreement and is a different thing to tell somebody.
    host.refuseRemovalAt = 1;
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const outcome = await ran(pane);
    expect(outcome, "the deck grew and the footer did not say so").toContain("a slide too many");
    expect(outcome, "claimed the untouched slides were untouched").not.toContain("The rest are as they were");
    expect(outcome, "invited a press that would strand another copy").toContain("trying again would add another");
  });

  it("says the deck MAY hold a slide too many when a read raises after the insert", async () => {
    // Nothing said whether the copy landed, so "the rest are as they were" is a
    // claim nobody checked — over a deck that may be a slide longer.
    host.duringInsert = () => {
      host.countRaises = true;
    };
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const outcome = await ran(pane);
    expect(outcome).toContain("may have a slide too many");
    expect(outcome).not.toContain("The rest are as they were");
  });

  it("does not draw the slide as the pane found it at boot over an insert made since", async () => {
    // The boot reads the deck too, with the tiles already clickable.
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    deckBase64 = await deckWithStampOn([0]);
    let release = (): void => {};
    host.holdRead = new Promise<void>((resolve) => {
      release = resolve;
    });
    const pane = await openPane();
    await settle();
    showFirstCategory(pane);
    (pane.querySelector('[data-action="tile"]') as HTMLElement).click();
    await waitFor("the insert to finish while the boot read is held", () => pane.querySelector(".outcome"));
    release();
    await quiet();
    (pane.querySelector('[data-action="tile"]') as HTMLElement).dispatchEvent(
      new MouseEvent("mouseover", { bubbles: true }),
    );
    await waitFor("the preview card", () => pane.querySelector(".card"));
    expect(pane.querySelectorAll(".ghost-held").length, "the slide as it was before the insert").toBe(0);
  });

  it("looks again at which slide the user is on once it is done", async () => {
    // The selection is not followed while the pane is busy, and the user may
    // have moved on during a run: the line under the header named the old slide.
    host.current = { index: 0, id: "256" };
    const pane = await askedToRemove();
    host.duringInsert = () => {
      host.current = { index: 2, id: "s2" };
    };
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await ran(pane);
    await quiet();
    expect(pane.querySelector(".slide")?.textContent).toContain("Slide 3");
  });

  it("removes nothing from a deck reordered while it was being read", async () => {
    const pane = await askedToRemove();
    host.duringRead = () => moveSlide(2, 0);
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const outcome = await ran(pane);
    expect(host.cycles).toBe(0);
    expect(host.removed).toEqual([]);
    expect(outcome).toContain("The removal did not start");
    expect(outcome).toContain("nothing was removed. Try again.");
  });

  it("removes nothing from a deck reordered just after it was read", async () => {
    const pane = await askedToRemove();
    host.afterRead = () => moveSlide(2, 0);
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const outcome = await ran(pane);
    expect(host.cycles).toBe(0);
    expect(outcome).toContain("The removal did not start");
  });

  it("does not cry stranded when the count disagrees but its delete LANDED", async () => {
    /**
     * The pair of the case above, and the reason a disagreeing count is no
     * longer enough on its own.
     *
     * Three realities produce one disagreement after the delete: our delete did
     * not land (the deck is one bigger), it landed and the user deleted a slide
     * (one smaller), it landed and the user added one (one bigger). The pane
     * read all three as the first and stopped with "the deck has a slide too
     * many: the copy was made but the original could not be taken away".
     *
     * Measured against a real PowerPoint on 2026-09-23: a slide deleted by hand
     * while a cycle was confirming produced exactly that sentence over a deck
     * with NO extra slide in it. The pane was wrong about the cause, and the
     * sentence sends the user looking for a duplicate that is not there.
     *
     * The count is made to disagree exactly as the case above does — and the
     * delete is made to LAND, which is the only difference between them.
     */
    // The count is made to disagree; the delete is left to LAND, which the fake
    // models by replacing the deleted slide's id at that index. The case above
    // is identical but for `refuseRemoval`, which is the fake saying it failed.
    host.missCountAt = 2;
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const outcome = await ran(pane);
    expect(outcome, "a deck the user had changed was reported as a stranded copy").not.toContain("a slide too many");
    expect(outcome, "and it sent them after a slide that is not there").not.toContain("trying again would add another");
    expect(outcome, "the cycle did its work and was not counted").toContain("Removed from 1 slide");
  });

  /** Wait for a run to finish: the footer is what says it did. */
  async function ran(pane: HTMLElement): Promise<string> {
    await waitFor("the removal to report a footer", () => pane.querySelector(".outcome")?.textContent);
    return pane.querySelector(".outcome")?.textContent ?? "";
  }

  it("asks first, and removes nothing while the question is up", async () => {
    const pane = await askedToRemove();
    expect(pane.querySelector(".tile-ask")?.textContent).toContain("cannot undo");
    expect(host.cycles).toBe(0);
  });

  it("does nothing at all if the question is answered no", async () => {
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-cancel"]') as HTMLElement).click();
    expect(pane.querySelector(".tile-ask")).toBeNull();
    expect(host.cycles).toBe(0);
  });

  it("stamps every selected slide, one cycle each, in the deck's own order", async () => {
    /**
     * `docs/DESIGN.md` section 5 has asserted "a stamp or a label with several
     * slides selected lands on every selected slide" since the record was
     * written, and nothing implemented it: `currentSlide` kept only
     * `selected.items[0]` and `insert` drove exactly one splice, one insert and
     * one removal. Selecting slides 2, 5 and 9 and clicking the Confidential
     * stamp put it on slide 2, left the other two untouched, and reported plain
     * success over all three.
     *
     * NOT one insert, whatever the record used to say.
     * `insertSlidesFromBase64` puts every slide of its package CONTIGUOUSLY
     * after one `targetSlideId` — `CLAUDE.md` records a run that put 37
     * generated slides ahead of a title slide — so rebuilt copies of scattered
     * slides would arrive in a block and the deck's order would be gone. One
     * cycle per slide, each aimed at its own target, is what keeps it.
     */
    indexMode = "ok";
    host.selectedSlides = [4, 1, 8];
    host.current = { index: 1, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);

    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    // SORTED, and one cycle each. Ascending matters: every cycle is net zero on
    // the slide count, so a later slide is still at the index this code
    // computed only if the earlier ones have already been put back.
    expect(
      spliced.map((one) => one.slide),
      "it did not splice into every selected slide, in order",
    ).toEqual([1, 4, 8]);
    expect(
      spliced.every((one) => one.target === "onto"),
      "a part went through the new-slide path",
    ).toBe(true);
    expect(host.removed, "each original was not taken away at its own position").toEqual([1, 4, 8]);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("Stamped 3 slides");
  });

  it("stamps the slides it was given even when the deck is reordered BETWEEN cycles", async () => {
    /**
     * The defect a real PowerPoint found on 2026-09-23, and the reason a run
     * carries slide ids now.
     *
     * The guard the runs already had compares the slide it aimed at with the
     * slide now at that index, INSIDE one cycle. A drag that lands between two
     * cycles moves nothing during a cycle, so there is nothing to compare —
     * and every position the run has still to visit now names a different
     * slide. Measured on a 59-slide run: the pane reported "Stamped 59 slides"
     * and 58 slides had gained one, with the slide that moved the one without
     * it. Nothing was lost; the count was wrong and a selected slide was
     * silently skipped.
     *
     * Here the deck is reordered after the FIRST cycle, by moving a slide the
     * run has not reached yet from the back to the front — which shifts every
     * later slide by one. Aiming by id, the run still lands on the three
     * slides it was given.
     */
    indexMode = "ok";
    host.selectedSlides = [1, 4, 8];
    host.current = { index: 1, id: "256" };
    // Twelve slides, so there is a slide 9 to drag. The deck the fake derives
    // is only as long as the selection reaches, and dragging an index that does
    // not exist moves nothing — which reads as the reorder having no effect.
    host.slides = 12;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);

    // A slide the run has NOT reached is dragged from the back to the front,
    // which pushes every slide the run still has to visit along by one.
    host.duringInsert = () => {
      if (host.cycles === 1) moveSlide(9, 0);
    };

    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    // Every selected slide, still. The SPLICE positions are the run's own
    // snapshot and do not move; the DELETES follow the live deck, where slide 9
    // has been dragged to the front and pushed the other two along by one.
    expect(
      spliced.map((one) => one.slide),
      "a reorder between cycles cost a selected slide its stamp",
    ).toEqual([1, 4, 8]);
    expect(host.removed, "the deletes did not follow the slides through the reorder").toEqual([2, 5, 9]);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "it counted a slide it had not stamped").toContain("Stamped 3 slides");
    // The pane's Undo is one insert deep and positional, so it cannot take back
    // three — and a button silently gone is worse than a sentence.
    expect(pane.querySelector('[data-action="undo"]'), "it offered an Undo it cannot honour").toBeNull();
    expect(outcome, "and did not say so").toMatch(/pane cannot undo/i);
  });

  it("says where a several-slide run has got to, rather than freezing on one sentence", async () => {
    /**
     * `docs/DESIGN.md` section 10: "The pane never shows an empty or broken
     * screen, and every message says what happened and what to do." A run over
     * several slides set its notice ONCE, before the loop, and never touched it
     * again — so the pane locked itself and sat on one frozen sentence for the
     * whole thing.
     *
     * That is not a cosmetic point on this host. The pane locks itself, not
     * PowerPoint, and each cycle is a splice, an insert, two count reads that
     * BACK OFF — `CLAUDE.md` records the web's count sitting at its old value
     * for 2.8 seconds — and a positional delete. Over a whole deck's worth of
     * selected slides that is minutes, with nothing on screen distinguishing
     * working from wedged.
     *
     * Nothing caps the run either: a stamp is bounded only by how many slides
     * the user selected. That question is in `docs/BACKLOG.md`, because a cap
     * needs a number and the number is the owner's.
     */
    indexMode = "ok";
    host.selectedSlides = [0, 2, 4];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    const notices = spliced.map((one) => one.notice);
    expect(notices.length, "three cycles were expected").toBe(3);
    expect(new Set(notices).size, "every cycle showed the same frozen sentence").toBe(3);
    // It names where it is and how far it goes, so the sentence is checkable
    // against the slide strip rather than merely reassuring.
    expect(notices[0]).toContain("1 of 3");
    expect(notices[2]).toContain("3 of 3");
  });

  it("keeps the options it was clicked with for the whole run, whatever the gear says meanwhile", async () => {
    indexMode = "ok";
    host.selectedSlides = [0, 2, 4];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    (pane.querySelector('[data-action="gear"]') as HTMLElement).click();
    const other = (): HTMLElement => pane.querySelector('[data-action="group"][aria-pressed="false"]') as HTMLElement;
    expect(other(), "no unpressed grouping option to press mid-run").not.toBeNull();
    host.duringInsert = () => other().click();
    (pane.querySelector('[data-action="tile"][data-id="markeringer-1"]') as HTMLElement).click();
    await idle(pane);
    expect(spliced.length).toBe(3);
    expect(new Set(spliced.map((one) => one.group)).size, "the run changed how it groups halfway").toBe(1);
  });

  it("says the deck MAY hold a slide too many when a read raises inside a stamping run", async () => {
    indexMode = "ok";
    host.selectedSlides = [0, 2, 4];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    host.duringInsert = () => {
      if (host.cycles === 2) host.countRaises = true;
    };
    (pane.querySelector('[data-action="tile"][data-id="markeringer-1"]') as HTMLElement).click();
    await idle(pane);
    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("1 of 3");
    expect(outcome).toContain("may have a slide too many");
    expect(outcome).not.toContain("The rest are as they were");
  });

  it("stops a several-slide run between cycles when Stop is pressed, leaving the rest untouched", async () => {
    /**
     * The pane locks itself for the whole of one of these, and a stamp is
     * bounded only by how many slides the user selected — so without a way out
     * the only way out is closing the task pane in the middle of an edit.
     *
     * BETWEEN cycles and never inside one. A cycle is an insert of a rebuilt
     * slide followed by a positional delete of the original, and stopping
     * between those two leaves the deck one slide longer carrying both — the
     * stranded state this whole path exists to avoid. So the cycle in flight
     * finishes, which is what lets the outcome say "the rest are as they were"
     * and mean it.
     */
    indexMode = "ok";
    host.selectedSlides = [0, 2, 4, 6];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    // Hold the FIRST splice, so the run is provably mid-flight when Stop is
    // pressed rather than already finished.
    let releaseSplice = (): void => undefined;
    host.spliceHold = new Promise<void>((r) => {
      releaseSplice = r;
    });

    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await waitFor("the first cycle to reach its splice", () => spliced.length > 0);

    const stop = pane.querySelector<HTMLElement>('[data-action="stop"]');
    expect(stop, "no way to stop a run that holds the pane for minutes").not.toBeNull();
    stop?.click();
    releaseSplice();
    await idle(pane);

    // The cycle in flight FINISHED — one slide stamped and taken back down to
    // size — and the other three were never begun.
    expect(spliced.length, "it stopped inside a cycle, or carried on past the press").toBe(1);
    expect(host.removed, "the cycle in flight was left half done").toEqual([0]);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("Stopped after 1 of 4 slides");
    expect(outcome, "a deliberate stop read as a failure").toContain("as they were");
    // Stopping is not a failure, so it does not send the user off to check the
    // deck by hand the way a stranded copy does.
    expect(pane.querySelector(".outcome.by-hand"), "a stop was marked as the user's to finish").toBeNull();
  });

  it("does not carry a Stop press into the next run", async () => {
    // The flag is cleared where the run ENDS, so a press arriving as the last
    // cycle completes cannot stop a run the user starts afterwards.
    indexMode = "ok";
    host.selectedSlides = [0, 2];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stampTile = (): HTMLElement =>
      [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
        (t) => t.dataset["id"] === "markeringer-1",
      ) as HTMLElement;

    // The first run is STOPPED — without a press there is no stale flag to
    // leave behind, and the case would prove nothing.
    let releaseSplice = (): void => undefined;
    host.spliceHold = new Promise<void>((r) => {
      releaseSplice = r;
    });
    stampTile().click();
    await waitFor("the first run to reach its splice", () => spliced.length > 0);
    pane.querySelector<HTMLElement>('[data-action="stop"]')?.click();
    releaseSplice();
    await idle(pane);
    expect(spliced.length, "the first run was not stopped, so there is no stale flag to test").toBe(1);

    // A second run, with no press of its own, which must go the whole way.
    const before = spliced.length;
    stampTile().click();
    await idle(pane);
    expect(spliced.length - before, "a stale Stop stopped a run nobody asked to stop").toBe(2);
  });

  it("leaves one selected slide to the ordinary insert, Undo and all", async () => {
    // `stampTargets` answers the empty list under two slides, which is what
    // hands the ordinary path back: a loop of one would report a different
    // sentence and disarm an Undo that works perfectly well.
    indexMode = "ok";
    host.selectedSlides = [1];
    host.current = { index: 1, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    expect(spliced.length, "one selected slide went round the several-slide loop").toBe(1);
    expect(pane.querySelector(".outcome")?.textContent ?? "").not.toContain("Stamped");
    expect(pane.querySelector('[data-action="undo"]'), "the ordinary insert lost its Undo").not.toBeNull();
  });

  it("leaves a WHOLE-SLIDE element alone however many slides are selected", async () => {
    // Section 5 gives the several-slide landing to a stamp or a label — a
    // PART. A whole-slide element with three slides selected would be three
    // copies of a slide the user asked for once.
    indexMode = "ok";
    host.selectedSlides = [0, 1, 2];
    host.current = { index: 0, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const tile = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "one-box",
    ) as HTMLElement;
    tile.click();
    await idle(pane);

    expect(spliced.length, "a whole-slide element was stamped onto every selected slide").toBe(1);
    expect(pane.querySelector('[data-action="undo"]'), "and lost its Undo with it").not.toBeNull();
  });

  it("does not cry stranded on a STAMP whose count disagrees but whose delete landed", async () => {
    /**
     * The same fix, the other call site. `deleteLanded` is shared between the
     * two runs, and this repository's own record is that a fix written once
     * gets applied to one of the two places that needed it — so the stamp half
     * is held here as the removal half is held above.
     */
    indexMode = "ok";
    host.selectedSlides = [1, 4];
    host.current = { index: 1, id: "256" };
    // The FIRST cycle's second count read: the one confirming its delete. The
    // delete itself lands, as it does in every case that does not refuse it.
    host.missCountAt = 2;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "a deck the user had changed was reported as a stranded copy").not.toContain("a slide too many");
    expect(outcome, "both cycles did their work and neither was counted").toContain("Stamped 2 slides");
  });

  it("stops at the first cycle it cannot confirm, and says how far it got", async () => {
    // The insert landed and the count would not come back, so this slide's
    // original is still there without the stamp and a stamped copy sits beside
    // it. "The rest are as they were" is false of that slide, and trying again
    // would add another copy.
    indexMode = "ok";
    host.selectedSlides = [1, 4];
    host.current = { index: 1, id: "256" };
    // The SECOND cycle's removal check: each cycle asks twice, so reads 1 and 2
    // are the first slide's and read 4 is the second slide's removal.
    host.missCountAt = 4;
    // The second cycle is the one that strands, so its delete is the one that
    // must not land; the first has to succeed for "1 of 2" to have a 1 in it.
    host.refuseRemovalAt = 2;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("Stamped 1 of 2 slides");
    expect(outcome, "it claimed the rest were untouched over a deck one slide longer").toContain("a slide too many");
    expect(outcome).not.toContain("as they were");
  });

  it("says the deck has a slide too many when a deletion masks the insert's count", async () => {
    /**
     * The defect measured on Windows on 2026-09-24, as a case.
     *
     * A run confirms each insert by counting: the deck should be one longer.
     * A user deleting a slide in that window takes the count back to where it
     * started, so the confirmation never arrives — and the cycle used to `break`
     * with `stranded` untouched, because a bare break assumed "the count did not
     * move" meant "the insert did not land".
     *
     * It had landed. The host round found SLIDE-010 twice, the stamp on the
     * copy and the original bare, and the pane said "The rest are as they were"
     * — which is the sentence a user does not act on.
     *
     * A COUNT cannot tell those apart. The ids can, and the creation id the
     * engine wrote is in the report, so `copyLanded` is asked instead.
     */
    indexMode = "ok";
    host.selectedSlides = [1, 4];
    host.current = { index: 1, id: "256" };
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());

    // The count does NOT confirm this cycle's insert...
    host.refuseAt = 2;
    host.duringInsert = () => {
      if (host.cycles !== 2) return;
      // ...and yet the copy IS in the deck, carrying the creation id the
      // stubbed splice reported. That is the state a user's deletion produces:
      // the insert landed and their deletion took the count back, so the count
      // says nothing happened while the deck holds a copy. The ids are the only
      // thing that can see it.
      host.ids = [...deckIds(), `900#${host.creationId}`];
    };

    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("Stamped 1 of 2 slides");
    expect(outcome, "it told the user nothing had changed over a deck holding the copy").toContain("a slide too many");
    expect(outcome).not.toContain("as they were");
  });

  it("still says the rest are as they were when the insert really did not land", async () => {
    /**
     * The other half, so the fix cannot be passed by always crying wolf. Here
     * the insert genuinely does nothing: no copy is in the deck, the count is
     * right to disagree, and "the rest are as they were" is TRUE.
     */
    indexMode = "ok";
    host.selectedSlides = [1, 4];
    host.current = { index: 1, id: "256" };
    // `refuseAt` is the cycle whose insert does not grow the deck at all.
    host.refuseAt = 2;
    // A deck whose host MARKS its ids, which is both hosts this repo has
    // measured. It matters: the default fake deck is `s0`, `s1`, … with no
    // suffix at all, which is a host that can say nothing about the copy — and
    // there "the rest are as they were" is a claim about a deck nobody looked
    // at. With marked ids and none of them the copy, the answer is a real NO
    // and the milder sentence is earned.
    host.ids = ["300#9001", "301#9002", "302#9003", "303#9004", "304#9005"];
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());

    const pane = await openPane();
    await settle();
    showEveryCategory(pane);
    const stamp = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "markeringer-1",
    ) as HTMLElement;
    stamp.click();
    await idle(pane);

    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome).toContain("Stamped 1 of 2 slides");
    expect(outcome, "a deck nothing was added to was reported as holding a copy").toContain("as they were");
    expect(outcome).not.toContain("slide too many");
  });

  it("does not let the question outlive an insert", async () => {
    /**
     * `noQuestion` is spread into every handler that can take a tile off the
     * screen — search, tags, category, star, clear, chip — and `insert` was not
     * one of them, although a successful insert rewrites `state.recent` through
     * `remember(…, RECENT_DEPTH)`, which DROPS the oldest id once the list is
     * six long. Tiles are not disabled while a question is open, so inserting
     * with one up is an ordinary thing to do.
     *
     * With Recent full and the question open on the oldest entry's Recent tile,
     * an insert of a seventh element left no tile with that key: the question
     * was drawn nowhere, the Remove button was suppressed on every tile because
     * one was notionally open, and nothing on screen said why or how to leave.
     * Escape was the only exit that is ABOUT the question, and the user had no
     * reason to reach for it.
     *
     * The rule is the one `noQuestion` already states — a question about a tile
     * does not outlive the tile — so an insert drops it, whether or not this
     * particular insert would have dropped that particular tile.
     */
    const pane = await askedToRemove();
    showEveryCategory(pane);
    expect(pane.querySelector(".tile-ask"), "the question is up to begin with").not.toBeNull();
    expect(pane.querySelector('[data-action="remove"]'), "and Remove is suppressed while it is").toBeNull();

    const tile = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "one-box",
    ) as HTMLElement;
    tile.click();
    await idle(pane);

    expect(pane.querySelector(".tile-ask"), "the question survived an insert").toBeNull();
    expect(
      pane.querySelector('[data-action="remove"]'),
      "and it was still suppressing Remove on every tile, with nothing on screen to lift it",
    ).not.toBeNull();
  });

  it("refuses a right-click while the question is open, rather than hiding a menu behind it", async () => {
    /**
     * `onContextMenu` did not look at `state.removing`. It called
     * `preventDefault` — taking the browser's own menu away — and set
     * `menuFor`, while `render` refuses to draw a tile menu while any question
     * is open. So the gesture did nothing at all, and the menu it had set
     * arrived later out of nowhere: `escapeCloses` puts "removing" above
     * "menu", so the first Escape answered the question "no" and the redraw
     * after it found `menuFor` still set and opened the menu on a tile the
     * user had right-clicked half a minute earlier.
     *
     * The two tiles are always different elements — `removableFrom` answers
     * slides only for a `part` and `offersOtherTarget` only for a `slide` — so
     * `render`'s `state.removing === undefined` term is a one-thing-open-at-a-
     * time rule enforced at the drawing end while the opening end did not know
     * about it.
     */
    const pane = await askedToRemove();
    showEveryCategory(pane);
    expect(pane.querySelector(".tile-ask"), "the question is up to begin with").not.toBeNull();
    const tile = [...pane.querySelectorAll<HTMLElement>('[data-action="tile"]')].find(
      (t) => t.dataset["id"] === "one-box",
    ) as HTMLElement;

    const cancelled = !tile.dispatchEvent(new MouseEvent("contextmenu", { bubbles: true, cancelable: true }));
    await settle();
    expect(cancelled, "it took the browser's menu for one of its own that it then refused to draw").toBe(false);
    expect(pane.querySelector('[data-action="other-target"]'), "a menu appeared over the question").toBeNull();

    // The Escape that answers the question must not hand back a menu with it.
    document.dispatchEvent(new KeyboardEvent("keydown", { key: "Escape", bubbles: true }));
    await settle();
    expect(pane.querySelector(".tile-ask"), "Escape did not close the question").toBeNull();
    expect(
      pane.querySelector('[data-action="other-target"]'),
      "the menu from the dead right-click opened on the way out of the question",
    ).toBeNull();
  });

  it("does not delete by position once the slide it aimed at has moved", async () => {
    /**
     * The removal runs an insert-then-positional-delete cycle per slide. The
     * INSERT aims by id — `insertPackage(report.base64, targetId)` — and so
     * survives a reorder. The DELETE aims by POSITION, `at`, computed from a
     * deck read taken before the run started, and nothing re-read the id in
     * between.
     *
     * The pane locks ITSELF, not PowerPoint, so a user can drag a slide in the
     * strip while the run is in flight — and `removeSlideAt` is
     * `slides.getItemAt(index).delete()`, which takes whatever is at that
     * position now. That is somebody's own content, deleted, and the pane
     * reporting success.
     *
     * The count check cannot catch it: the cycle adds one slide and removes
     * one, so `countReaching(before)` agrees whichever slide went. Measured in
     * this harness before the fix — one `slideIdAt` call for a one-slide run,
     * and `removed` was `[0]` however the deck had been reordered.
     *
     * `insert` grew exactly this guard in #127 and `stampEvery` was built with
     * it; this path, the only one that takes content OUT of a deck, was
     * missed by both.
     */
    const pane = await askedToRemove();
    // The slide is DRAGGED AWAY ENTIRELY inside the cycle — deleted from the
    // deck while the run held it. There is then no position that is safe to
    // delete, and the copy this cycle landed is already in there.
    host.duringInsert = () => dropSlide(0);

    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await idle(pane);

    expect(host.removed, "it deleted by position after the slot had changed hands").toEqual([]);
    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "and said nothing about the copy it had already landed").toContain("a slide too many");
  });

  it("FOLLOWS a slide that merely moved, instead of stranding a copy for it", async () => {
    /**
     * The other half of the same window, and the reason the runs now carry
     * slide IDS rather than the positions they were handed.
     *
     * A drag is the ordinary thing a user does while a run of cycles holds the
     * pane for minutes. Refusing it — which is what a position CHECK can do,
     * because a check can only say yes or no — costs the user a stranded
     * duplicate they then have to find and delete by hand. Asking WHERE the
     * slide is instead costs nothing: the delete is still aimed at the slide
     * this cycle replaced, by its own id, and it is simply somewhere else.
     *
     * Measured on Windows on 2026-09-23: a drag landing inside a cycle
     * stranded a copy and said so, and a drag landing BETWEEN two cycles was
     * not seen at all, because nothing moves during a cycle for a check to
     * notice. The run then reported one more slide stamped than the deck had
     * gained. Following by id answers both.
     */
    const pane = await askedToRemove();
    // The slide the cycle is working on is dragged from the front to the back
    // of the deck, mid-cycle. Its id does not change; only where it sits does.
    host.duringInsert = () => moveSlide(0, 2);

    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await idle(pane);

    expect(host.removed, "it did not follow the slide to where it had been dragged").toEqual([2]);
    const outcome = pane.querySelector(".outcome")?.textContent ?? "";
    expect(outcome, "an ordinary drag was reported as a stranded copy").not.toContain("a slide too many");
  });

  it("says which slide it is on, rather than one sentence for the whole run", async () => {
    /**
     * The same freeze the several-slide stamp had, on the path that takes
     * content OUT of a deck. The notice was set once before the loop and never
     * touched again, so the pane locked itself and sat on one sentence through
     * a run of cycles that each cost a splice, an insert, two count reads that
     * BACK OFF — the web's count sat at its old value for 2.8 seconds — and a
     * positional delete.
     *
     * `docs/DESIGN.md` section 10 asks every message to say what happened. A
     * sentence that stops being true the moment the first cycle finishes is not
     * one.
     */
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await idle(pane);

    // One cycle here; the run over two below holds the sentence changing
    // between cycles.
    expect(host.noticesSeen.length, "one cycle was expected").toBe(1);
    expect(host.noticesSeen[0], "the notice did not say which slide or how far").toContain("slide 1, 1 of 1");
  });

  /**
   * The loop itself, past its first iteration.
   *
   * Every case above drives ONE cycle, because until 2026-09-23 the fixture
   * could not put the element on two slides. So the break, the stranded flag
   * and the per-cycle id guard were each held only where the loop has nothing
   * after them — a `break` that should have been a `continue`, or a guard read
   * once before the loop instead of inside it, passed every case in the file.
   * The stamp here sits on slides 1 and 3 of three, so there is a slide
   * BETWEEN the two the run must leave alone.
   */
  describe("over more than one slide", () => {
    it("takes it off every slide it is on, in order, and leaves the slide between alone", async () => {
      const pane = await askedToRemove([0, 2]);
      expect(pane.querySelector(".tile-ask")?.textContent, "the fixture put it on both").toContain("slides 1 and 3");
      (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
      const outcome = await ran(pane);

      expect(host.cycles, "one insert-then-remove per slide").toBe(2);
      expect(host.removed, "each cycle deleted its own original, and nothing else").toEqual([0, 2]);
      expect(host.noticesSeen, "the notice said where the run had got to at each cycle").toEqual([
        expect.stringContaining("slide 1, 1 of 2"),
        expect.stringContaining("slide 3, 2 of 2"),
      ]);
      expect(outcome).toBe("Removed from 2 slides.");
    });

    it("stops at the first cycle that does not land, and does not start the next", async () => {
      // `refuseAt` makes the FIRST cycle's insert count disagree: nothing
      // landed, so the deck is untouched. The loop must break there — a
      // `continue` in its place would press on to slide 3 and report two
      // slides' worth of work over a run that failed on the first.
      host.refuseAt = 1;
      // A host that MARKS its ids, so "nothing landed" is a fact this cycle can
      // establish rather than assume. The default fake deck is `s0`, `s1`, …
      // with no suffix, which is a host that can say nothing about the copy —
      // and there the pane is now deliberately cautious.
      host.ids = ["300#9001", "301#9002", "302#9003", "303#9004", "304#9005"];
      const pane = await askedToRemove([0, 2]);
      (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
      const outcome = await ran(pane);

      expect(host.cycles, "the second cycle ran after the first had failed").toBe(1);
      expect(host.removed, "a position was deleted after an insert that did not land").toEqual([]);
      expect(outcome).toContain("Removed from 0 of 2 slides");
      expect(outcome).not.toContain("a slide too many");
    });

    it("counts the slide it finished and says the deck is a slide longer when the second strands", async () => {
      // Count reads, counted from one: cycle 1's insert (1) and delete (2),
      // cycle 2's insert (3) and delete (4). Missing the FOURTH strands the
      // second slide after the first was seen all the way through, which is the
      // case the flag and `done` have to agree about.
      host.missCountAt = 4;
      // And the second cycle's delete did NOT land, which is what strands it.
      // A disagreeing count alone no longer says so: the cycle asks whether the
      // slide it aimed at actually went, so that a deck the USER changed under
      // it is not reported as a copy left behind.
      host.refuseRemovalAt = 2;
      const pane = await askedToRemove([0, 2]);
      (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
      const outcome = await ran(pane);

      expect(host.cycles).toBe(2);
      expect(outcome, "the finished slide was not counted").toContain("Removed from 1 of 2 slides");
      expect(outcome, "the stranded copy on the second slide went unmentioned").toContain("a slide too many");
    });

    it("skips a slide deleted between cycles, and goes on to the one after it", async () => {
      // The per-cycle id guard, at the iteration it exists for — and on THREE
      // slides, because with two the gone slide is the last one and a `break`
      // in place of the `continue` would pass. Slide 2 goes while cycle 1 is
      // inside its insert. Cycle 2 then finds no slide with its id and must
      // delete nothing; cycle 3 must still run, against slide 3 wherever it now
      // sits.
      host.duringInsert = () => {
        if (host.cycles === 1) dropSlide(1);
      };
      const pane = await askedToRemove([0, 1, 2]);
      (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
      const outcome = await ran(pane);

      expect(host.cycles, "the gone slide got a cycle, or the one after it did not").toBe(2);
      // Slide 3 has moved up to index 1 once slide 2 went, so its delete is
      // aimed there — by id, which is the point.
      expect(host.removed, "a position was deleted for the slide that had gone").toEqual([0, 1]);
      expect(outcome).toContain("Removed from 2 of 3 slides");
    });

    it("stops between cycles when asked, and says the rest are as they were", async () => {
      // Pressed from inside the first cycle, which is the only moment a Stop
      // can arrive in this harness — and the flag is read at the TOP of the
      // next iteration, so the first slide still finishes.
      host.duringInsert = () => {
        if (host.cycles === 1) document.querySelector<HTMLElement>('[data-action="stop"]')?.click();
      };
      const pane = await askedToRemove([0, 2]);
      (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
      const outcome = await ran(pane);

      expect(host.cycles, "the run went on past the Stop").toBe(1);
      expect(host.removed, "the first slide did not finish").toEqual([0]);
      expect(outcome).toBe("Stopped after 1 of 2 slides. The rest are as they were.");
    });
  });

  it("drops the question when a search takes its tile off the screen", async () => {
    // The question is drawn ON the tile and nowhere else, and while one is open
    // the Remove button is suppressed on EVERY tile. So a search that filtered
    // the tile away left the pane with no question on screen, no Remove button
    // anywhere, and only Escape — which nothing on screen said — to get out of
    // it. A question about a tile does not outlive the tile.
    const pane = await askedToRemove();
    expect(pane.querySelector(".tile-ask"), "the question is up to begin with").not.toBeNull();

    // Re-queried between the two: every `set` rebuilds the pane's children, so
    // the box held across a redraw is a detached node whose events reach
    // nothing.
    const type = async (text: string): Promise<void> => {
      const box = pane.querySelector<HTMLInputElement>('[data-action="search"]') as HTMLInputElement;
      box.value = text;
      box.dispatchEvent(new Event("input", { bubbles: true }));
      await settle();
    };
    await type("zzzzzz");
    await type("");

    expect(pane.querySelector(".tile-ask"), "the question survived its tile").toBeNull();
    // The category is still open, so the tile is back on screen — and it
    // carries its Remove button again, which is what the open question was
    // suppressing everywhere.
    expect(pane.querySelector('[data-action="remove"]'), "no tile offered Remove any more").not.toBeNull();
    expect(host.cycles, "and nothing was removed on the way").toBe(0);
  });

  it("drops it when the star that drew the tile is pressed", async () => {
    // The Favourites section is drawn from `state.favourites`, so un-starring
    // empties it — and a question open on a tile THERE goes with it, leaving
    // the Remove button suppressed on every other tile and nothing on screen
    // saying why. The star sits on the same tile as the Remove button and
    // stays enabled while the question is up.
    const pane = await askedToRemove();
    expect(pane.querySelector(".tile-ask")).not.toBeNull();
    (pane.querySelector('[data-action="star"]') as HTMLElement).click();
    await settle();
    expect(pane.querySelector(".tile-ask"), "the question outlived the tile it was on").toBeNull();
    expect(pane.querySelector('[data-action="remove"]'), "and it was still suppressing Remove").not.toBeNull();
  });

  it("drops it when the category it is in is collapsed, which hides the tile too", async () => {
    // Collapsing hides the question either way, since the question is drawn on
    // the tile — so the evidence has to be what is left AFTER the category is
    // opened again: the question gone rather than waiting there, and the Remove
    // button it was suppressing back on the tile.
    const pane = await askedToRemove();
    expect(pane.querySelector(".tile-ask")).not.toBeNull();
    const stamps = (): HTMLElement | undefined =>
      [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')].find((c) => c.dataset["key"] === "stamps");
    stamps()?.click();
    await settle();
    stamps()?.click();
    await settle();
    expect(pane.querySelector(".tile-ask"), "the question was waiting where it was left").toBeNull();
    expect(pane.querySelector('[data-action="remove"]'), "and it was still suppressing Remove").not.toBeNull();
    expect(host.cycles).toBe(0);
  });

  it("disarms the Undo, because the entry no longer describes the deck", async () => {
    /**
     * `undoable` holds the WHOLE deck as it was before an earlier insert.
     * Undoing after a deck-wide removal replays the plan against a deck that
     * has moved on: the slide goes back from bytes that predate the removal, so
     * the element the user just took off comes back on it — and every count
     * check agrees, because a removal cycle is insert-then-remove and is net
     * zero on the slide count. The pane printed "Undone." over it.
     *
     * Both controls are on screen at once in the ordinary flow: the footer's
     * Undo and the tile's "Remove from N slides".
     */
    const pane = await askedToRemove();

    // ARM the Undo first, or this asserts nothing: `askedToRemove` inserts
    // nothing, so without this the button is absent either way. Cancel the
    // question, insert an element, check the Undo is really there, then ask
    // again and remove.
    (pane.querySelector('[data-action="remove-cancel"]') as HTMLElement).click();
    await settle();
    // `askedToRemove` leaves the host with no selection, and an insert refuses
    // without one.
    host.current = { index: 0, id: "256" };
    (pane.querySelector('[data-action="tile"][data-id="markeringer-1"]') as HTMLElement).click();
    await waitFor("the insert to arm an Undo", () => pane.querySelector('[data-action="undo"]'));
    await idle(pane);
    expect(pane.querySelector('[data-action="undo"]'), "nothing to disarm, so the case proves nothing").not.toBeNull();

    (pane.querySelector('[data-action="remove"]') as HTMLElement).click();
    await settle();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await ran(pane);

    expect(pane.querySelector('[data-action="undo"]'), "a stale Undo survived the removal").toBeNull();
    expect(pane.querySelector('[data-action="move"]'), "and so did the offer that runs the same undo").toBeNull();
  });

  it("runs one insert-and-remove cycle per slide once it is answered yes", async () => {
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    expect(await ran(pane)).toContain("Removed from 1 slide");
    expect(host.cycles).toBe(1);
  });

  it("stops at the first step the deck's own size does not confirm", async () => {
    // The rule the insert path is built on: the DELTA is the evidence, and a
    // loop that pressed on past a step it could not verify would be editing a
    // deck whose shape it has already misread.
    host.refuseAt = 1;
    // A host that MARKS its ids, so "the deck is untouched" is established
    // rather than assumed; on one that marks nothing the pane now says it
    // could not tell, which is the honest answer there.
    host.ids = ["300#9001", "301#9002", "302#9003", "303#9004", "304#9005"];
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    const said = await ran(pane);
    expect(said).toContain("Removed from 0 of 1 slides");
    expect(said).toContain("as they were");
    expect(pane.querySelector(".outcome.by-hand")).not.toBeNull();
  });

  it("forgets what it knew about the deck afterwards, rather than showing a stale list", async () => {
    const pane = await askedToRemove();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await ran(pane);
    // Back to "never asked": the deck has changed under the pane, and the list
    // it read is about the deck as it was.
    expect(pane.querySelector('[data-action="used"]')?.textContent).toBe("See what this deck already uses");
  });
});

describe("the focus across an insert", () => {
  /**
   * `render` disables EVERY tile while `state.busy`, and `focus()` on a
   * disabled button is a no-op — checked on this jsdom: focusing a disabled
   * button leaves `activeElement` where it was. `insert` sets `busy`
   * synchronously, so the first redraw of an insert rebuilt the tile the user
   * had just pressed Enter on, disabled; the restore found it and could not
   * focus it, and the old node had already been detached by `render`. Focus
   * fell to `<body>` — and STAYED there, because the next draw saw
   * `activeElement` outside `root()` and so had no `held` to restore at all.
   *
   * `docs/DESIGN.md` section 9 promises the arrow keys move between the tiles.
   * After one insert they did not: the next ArrowDown reached `arrowTo` with an
   * index of -1, which clamps to 0, putting the user back at the top of the
   * library — and a screen-reader user lost their place entirely.
   *
   * Found by two independent lenses of the 2026-09-23 hunt, which is the
   * strongest signal in that set.
   */
  it("comes back to the tile once the insert lets go of it", async () => {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    const pane = await openPane();
    await settle();
    showEveryCategory(pane);

    const pick = (): HTMLButtonElement | null =>
      pane.querySelector<HTMLButtonElement>('[data-action="tile"][data-id="one-box"]');
    expect(pick(), "no tile to insert from").not.toBeNull();

    // Focusing a tile arms its preview and redraws, so the node is replaced —
    // the same trap that made an earlier case click a menu that no longer
    // existed. Re-queried after every redraw, never held across one.
    pick()?.focus();
    await idle(pane);
    expect(document.activeElement, "the tile did not take focus").toBe(pick());

    pick()?.click();
    await idle(pane);

    // Once the tiles are enabled again the focus is back on the one the user
    // pressed, rather than on <body>. This is the assertion the defect failed:
    // it was on <body> from the first redraw of the insert onwards.
    const back = pick();
    expect(back, "the tile did not come back").not.toBeNull();
    expect(back?.disabled, "still busy, so this case is not measuring what it says").toBe(false);
    expect(document.activeElement, "focus was left on the document body").toBe(back);
  });
});

describe("a removal asks the deck it is about to change", () => {
  /** A deck of three slides carrying the part on the ones named, 1-based. */
  async function deckTagging(slides: number[]): Promise<string> {
    const pkg = await Pkg.open(
      await makeDeck([{ paragraphs: [["First"]] }, { paragraphs: [["Second"]] }, { paragraphs: [["Third"]] }]),
    );
    for (const n of slides) {
      const path = `ppt/slides/slide${n}.xml`;
      const doc = await pkg.doc(path);
      const shape = doc.getElementsByTagName("p:sp")[0] as unknown as Element;
      await writeShapeTags(pkg, path, shape, [
        [TAG_ELEMENT, "markeringer-1"],
        [TAG_CATALOGUE, "v1"],
      ]);
    }
    return pkg.toBase64();
  }

  it("re-derives which slides carry it, instead of trusting the list the question was asked about", async () => {
    // The list behind "Remove from N slides" comes from an EARLIER read. In
    // between, the user can add a slide, delete one, or drag them around — the
    // list is 1-based positions, and a position that has moved names a
    // different slide. Here the pane reads a deck carrying the part on two
    // slides, and the deck it is then handed carries it on one.
    indexMode = "ok";
    deckBase64 = await deckTagging([1, 2]);
    const pane = await openPane();
    await settle();
    (pane.querySelector('[data-action="used"]') as HTMLElement).click();
    await waitFor('"Used in this deck" to list where the part is', () => pane.querySelector(".used-list"));
    expect(pane.querySelector(".used-where")?.textContent).toBe("slides 1 and 2");

    // The deck moves on under the pane.
    deckBase64 = await deckTagging([1]);

    const stamps = [...pane.querySelectorAll<HTMLElement>('[data-action="category"]')].find(
      (c) => c.dataset["key"] === "stamps",
    );
    stamps?.click();
    expect(pane.querySelector('[data-action="remove"]')?.textContent).toBe("Remove from 2 slides");
    (pane.querySelector('[data-action="remove"]') as HTMLElement).click();
    (pane.querySelector('[data-action="remove-go"]') as HTMLElement).click();
    await waitFor("the removal to report a footer", () => pane.querySelector(".outcome")?.textContent);
    const said = pane.querySelector(".outcome")?.textContent ?? "";
    // One slide carries it now, so one cycle runs and the footer counts what
    // the DECK said. Trusting the list gives "Removed from 1 of 2 slides" and
    // an attempt against a slide that holds nothing of ours.
    expect(said).toContain("Removed from 1 slide");
    expect(said).not.toContain("of 2");
    expect(host.cycles).toBe(1);
  });
});

describe("a deck read that the deck outran", () => {
  /**
   * The race the pane is BUILT to allow, and the one it was losing.
   *
   * "Used in this deck" reads the whole deck, and the pane deliberately stays
   * usable while it does — `docs/DESIGN.md` section 4 and `render.ts` both say
   * so, because the read's cost on a fifty-megabyte deck is section 13's sixth
   * open question and locking the pane for an unmeasured wait is the worse
   * trade. So an insert can finish in the middle of a read.
   *
   * When it did, the read landed second and overwrote `used` and `onSlide` with
   * its answer — which was about the deck as it stood BEFORE the insert. The
   * preview card's grey boxes rolled back to the slide as it was, and the list
   * said, in as many words, **"Nothing from the library is in this deck yet"** —
   * measured 2026-09-12, with the guard removed, one second after the user
   * watched an element land. No error and no notice, and nothing in the suite
   * reaching it: every case here ran the read and the insert one after the
   * other.
   *
   * Found by reading the guards rather than by a failure: `readUsed` and
   * `jumpTo` check `state.reading`, and `insert`, `undo` and `removeEverywhere`
   * do not. An asymmetric lock is either a bug or a comment, and this one had
   * no comment.
   */
  async function readingWhileInserting(): Promise<HTMLElement> {
    indexMode = "ok";
    host.current = { index: 0, id: "256" };
    host.held = 1;
    deckBase64 = await Pkg.open(await makeDeck([{ paragraphs: [["First"]] }])).then((p) => p.toBase64());

    const pane = await openPane();
    await settle();

    // Armed AFTER the pane has booted, which is the whole of what makes this
    // case deterministic.
    //
    // The stub holds the FIRST `readDeck` call, and the pane already makes one
    // of its own while it starts up — so a hold armed before `openPane` was
    // taken by THAT read, and the read this case is about ran unheld. Measured
    // here on 2026-09-14 by counting the calls: the hold landed on read 1, and
    // "Used in this deck" was read 2. The case still passed most of the time,
    // for a reason that had nothing to do with the hold — the read's zip work
    // is slower than the insert, usually. When it was not, the read finished
    // before the insert had bumped `deckEdits`, there was nothing stale to
    // throw away, and the case went red about a notice it had never given the
    // pane a reason to draw. One run in four on a loaded box, and it went red
    // twice in CI before that.
    let release = (): void => {};
    host.holdRead = new Promise<void>((resolve) => {
      release = resolve;
    });

    // The read starts and stops at its first await, holding `reading`.
    (pane.querySelector('[data-action="used"]') as HTMLElement).click();
    await settle();

    // The insert runs all the way through underneath it — which the pane allows
    // on purpose, and which is the whole point of the case.
    //
    // Waited on its FOOTER, not on the splice being asked for. The splice is the
    // insert's first step, not its last, and a `settle()` after it is a guess
    // that the rest fits in one turn of the event loop. On a loaded box it does
    // not: the read was released mid-insert, landed first, and the notice this
    // case is about was never drawn — measured here on 2026-09-14, one run in
    // four with the whole suite running beside it. The insert's own `readDeck`
    // is the SECOND call and is not the one being held, so it can reach its
    // footer while the read is still stopped.
    showFirstCategory(pane);
    (pane.querySelector('[data-action="tile"]') as HTMLElement).click();
    await waitFor("the insert to finish while the read is held", () => pane.querySelector(".outcome"));

    release();
    // Waited on the READ ending, not on a `.notice` appearing. `.notice` is also
    // where the insert says "Inserting…", so the old wait could be satisfied by
    // the insert's own notice and return before the read had resumed at all —
    // after which a single `settle()` decided the case. Nothing but `readUsed`
    // touches `reading`, so the ask button's label is the one signal here that
    // the insert cannot forge.
    const asking = (): HTMLElement | null => pane.querySelector('[data-action="used"]');
    await waitFor(
      "the held read to end once it is released",
      () => asking() !== null && asking()?.textContent?.includes("Reading") === false,
    );
    await settle();
    return pane;
  }

  it("throws the stale answer away rather than writing it over what the insert learned", async () => {
    const pane = await readingWhileInserting();
    expect(spliced.length, "the insert really did run during the read").toBe(1);
    expect(pane.textContent).toContain("The deck changed while it was being read");
  });

  it("does not leave the pane saying it is still reading", async () => {
    // The other half: discarding the answer must still end the read, or the
    // button says "Reading this deck…" for as long as the pane is open and
    // nothing can ask again.
    const pane = await readingWhileInserting();
    const ask = pane.querySelector<HTMLButtonElement>('[data-action="used"]');
    expect(ask?.disabled, "asking again is what the notice tells them to do").toBe(false);
    expect(ask?.textContent).not.toContain("Reading");
  });
});
