import { describe, expect, it } from "vitest";
import { GLOBAL_KEY } from "../src/host/memory.js";
import { EMPTY, type PaneState } from "../src/pane/steps.js";
import { firstVisit, restored, shouldRestoreScroll, storedScroll, writes } from "../src/pane/storage.js";

/**
 * What the pane remembers and where (`docs/DESIGN.md` section 4).
 *
 * These rules were written inside `src/pane/main.ts`, which is excluded from
 * the coverage floor on the grounds that it is Office.js calls and DOM plumbing.
 * They are neither, so for as long as they lived there they were exempt from a
 * floor they should always have been under. Moving them into
 * `src/pane/storage.ts` is what this file exists to make good on: every branch
 * below was unmeasured until 2026-09-12.
 */
const state: PaneState = {
  ...EMPTY,
  favourites: ["one-box"],
  coached: true,
  recent: ["one-box", "marker"],
  open: ["boxes"],
  query: "flow",
  tags: ["stamp"],
  chosen: "one-box",
};

describe("what comes back out of the two buckets", () => {
  it("takes the favourites and the first-run flag from the MACHINE's bucket", () => {
    // A star is a statement about the library and the coach marks are
    // "dismissed once", so neither may come from the deck's half.
    const got = restored({ favourites: ["a"], coached: true }, { favourites: ["b"], coached: false });
    expect(got.favourites).toEqual(["a"]);
    expect(got.coached).toBe(true);
  });

  it("takes everything about how the library was being read from the DECK's", () => {
    const got = restored({}, { query: "flow", tags: ["stamp"], open: ["boxes"], recent: ["one-box"] });
    expect(got.query).toBe("flow");
    expect(got.tags).toEqual(["stamp"]);
    expect(got.open).toEqual(["boxes"]);
    expect(got.recent).toEqual(["one-box"]);
  });

  it("fills the settings in from the defaults, so an older bucket gains a new one", () => {
    // A bucket written before a setting existed must not leave that setting
    // undefined — the gear would draw a control with no value in it.
    const got = restored({}, { settings: { target: "new" } as PaneState["settings"] });
    expect(got.settings).toEqual({ ...EMPTY.settings, target: "new" });
  });

  it("falls back, option by option, on a stored setting the pane cannot be in", () => {
    const settings = { target: "beside", group: "yes", colours: "library" } as unknown as PaneState["settings"];
    expect(restored({}, { settings }).settings).toEqual({ ...EMPTY.settings, colours: "library" });
    expect(restored({}, { settings: null as unknown as PaneState["settings"] }).settings).toEqual(EMPTY.settings);
    const other = { target: "new", group: !EMPTY.settings.group, colours: "deck" } as PaneState["settings"];
    expect(restored({}, { settings: other }).settings, "and keeps each one it can be in").toEqual(other);
  });

  it("answers an empty pane for two empty buckets rather than undefined fields", () => {
    const got = restored({}, {});
    expect(got.favourites).toEqual([]);
    expect(got.coached).toBe(false);
    expect(got.recent).toEqual([]);
    expect(got.open).toEqual([]);
    expect(got.query).toBe("");
    expect(got.tags).toEqual([]);
    expect(got.settings).toEqual(EMPTY.settings);
  });

  it("ignores a stored value that is not the type it should be", () => {
    // Hand-edited storage, or a bucket written by a build that spelled a field
    // differently. The pane opens either way: a wrong value costs that field,
    // never the open.
    const got = restored({}, { query: 7 as unknown as string, chosen: 7 as unknown as string });
    expect(got.query).toBe("");
    expect(got).not.toHaveProperty("chosen");
  });

  it("leaves `chosen` out entirely rather than carrying an undefined one", () => {
    expect(restored({}, {})).not.toHaveProperty("chosen");
    expect(restored({}, { chosen: "one-box" }).chosen).toBe("one-box");
  });
});

describe("how far down the list", () => {
  it("reads a positive number and nothing else", () => {
    expect(storedScroll({ scroll: 640 })).toBe(640);
    expect(storedScroll({})).toBe(0);
    expect(storedScroll({ scroll: 0 })).toBe(0);
    // The cut-off is zero and nothing else. One pixel is a scroll, and comes
    // back as one: "never scrolled" is the only value that reads as no value.
    expect(storedScroll({ scroll: 1 })).toBe(1);
    // Negative, not-a-number and infinite all mean "no usable value", because
    // the alternative is scrolling somebody to NaN on open.
    expect(storedScroll({ scroll: -20 })).toBe(0);
    expect(storedScroll({ scroll: Number.NaN })).toBe(0);
    expect(storedScroll({ scroll: Number.POSITIVE_INFINITY })).toBe(0);
    expect(storedScroll({ scroll: "640" })).toBe(0);
  });
});

describe("what gets written, and to how many keys", () => {
  it("splits the two halves when the host named a deck", () => {
    const out = writes("ssf-slide-elements:deadbeef", state, 640);
    expect(out.map(([key]) => key)).toEqual([GLOBAL_KEY, "ssf-slide-elements:deadbeef"]);
    expect(out[0]?.[1]).toEqual({ favourites: ["one-box"], coached: true });
    const deck = out[1]?.[1] as Record<string, unknown>;
    expect(Object.keys(deck).sort()).toEqual(["chosen", "open", "query", "recent", "scroll", "settings", "tags"]);
    // The deck's half must not carry the machine's, or a second deck would
    // inherit somebody's stars.
    expect(deck).not.toHaveProperty("favourites");
  });

  it("writes ONE merged key when the host would not name a deck", () => {
    // Two writes under the same key leave the second overwriting the first a
    // moment later, so the unsaved-deck fallback has to merge rather than
    // repeat. This is the rule that branch exists for.
    const out = writes(GLOBAL_KEY, state, 640);
    expect(out).toHaveLength(1);
    expect(out[0]?.[0]).toBe(GLOBAL_KEY);
    const both = out[0]?.[1] as Record<string, unknown>;
    expect(both["favourites"]).toEqual(["one-box"]);
    expect(both["query"]).toBe("flow");
  });

  it("leaves out a scroll of zero and a `chosen` nobody picked", () => {
    const deck = writes("ssf-slide-elements:deadbeef", { ...state, chosen: undefined }, 0)[1]?.[1] as Record<
      string,
      unknown
    >;
    expect(deck).not.toHaveProperty("scroll");
    expect(deck).not.toHaveProperty("chosen");
  });

  it("writes the smallest scroll there is, because the cut-off is zero", () => {
    // The pair of the case above: a scroll is left out for "never scrolled"
    // and for nothing else, so one pixel is written rather than rounded away.
    const deck = writes("ssf-slide-elements:deadbeef", state, 1)[1]?.[1] as Record<string, unknown>;
    expect(deck["scroll"]).toBe(1);
  });

  it("round-trips: what it writes is what `restored` reads back", () => {
    // The two halves are written by one function and read by another, and a
    // field renamed in one of them would go quiet rather than fail. This is the
    // case that would not.
    const out = writes("ssf-slide-elements:deadbeef", state, 640);
    const machine = out[0]?.[1] as Record<string, unknown>;
    const deck = out[1]?.[1] as Record<string, unknown>;
    const back = restored(machine, deck);
    expect(back.favourites).toEqual(state.favourites);
    expect(back.coached).toBe(true);
    expect(back.query).toBe(state.query);
    expect(back.tags).toEqual(state.tags);
    expect(back.open).toEqual(state.open);
    expect(back.recent).toEqual(state.recent);
    expect(back.chosen).toBe(state.chosen);
    expect(storedScroll(deck)).toBe(640);
  });
});

describe("whether to put the scroll back on this draw", () => {
  it("only once, only with tiles, and only if there is somewhere to go", () => {
    expect(shouldRestoreScroll({ restored: false, kept: 640, hasTiles: true })).toBe(true);
    // Already done: a later draw is the user's own doing.
    expect(shouldRestoreScroll({ restored: true, kept: 640, hasTiles: true })).toBe(false);
    // No tiles yet: the loading screen is one short paragraph, and scrolling
    // that to 640 leaves the user looking at nothing.
    expect(shouldRestoreScroll({ restored: false, kept: 640, hasTiles: false })).toBe(false);
    // Never scrolled.
    expect(shouldRestoreScroll({ restored: false, kept: 0, hasTiles: true })).toBe(false);
    // One pixel is somewhere to go: the cut-off sits at zero, the same place
    // `storedScroll` and `writes` put it.
    expect(shouldRestoreScroll({ restored: false, kept: 1, hasTiles: true })).toBe(true);
  });
});

describe("telling a deck nobody has opened from one whose user shut everything", () => {
  /**
   * The distinction exists for one caller: the first-visit open, which puts the
   * top category on screen so a new deck does not show a column of shut
   * headings and no elements.
   *
   * `restored` cannot answer it. `PaneState.open` is a list, so an absent
   * field and an empty one both arrive as `[]` — and reading them the same
   * would re-open the top category every time somebody closed it, which is the
   * pane arguing with the user about their own deck.
   */
  it("says yes for a deck with nothing stored", () => {
    expect(firstVisit({})).toBe(true);
  });

  it("says NO for a deck whose user closed every category", () => {
    // The case the whole function is for. An empty list is a decision.
    expect(firstVisit({ open: [] })).toBe(false);
  });

  it("says no for a deck with categories open", () => {
    expect(firstVisit({ open: ["boxes"] })).toBe(false);
  });

  it("says YES for a bucket whose open is not a list at all", () => {
    // Nothing this pane wrote puts anything but a list here, so a bucket
    // holding something else is as good as never written. Saying no left the
    // deck opening with every category shut and nothing to open one.
    expect(firstVisit({ open: "boxes" as unknown as string[] })).toBe(true);
    expect(firstVisit({ open: 3 as unknown as string[] })).toBe(true);
  });

  it("asks the field the pane always writes, so any saved deck answers no", () => {
    // `writes` puts `open` in on every save whatever its value, which is what
    // makes its absence mean "never written" rather than "nothing was open".
    const [, deck] = writes("deck-1", { ...EMPTY, open: [] }, 0);
    expect(firstVisit(deck?.[1] ?? {})).toBe(false);
  });
});

describe("a bucket holding something the pane never wrote", () => {
  /**
   * Nothing validates what goes INTO storage — the pane writes its own state
   * and reads it back, and this file is the only check between the two. The
   * four list fields were read with `??`, which catches `undefined` and `null`
   * and lets every other shape through.
   *
   * That is not a cosmetic hole. `PaneState` says all four are `string[]`, and
   * the pane reads them as lists on the FIRST draw: `state.tags.every` in
   * `search.ts`, `state.favourites.includes` in `render.ts`. A string answers
   * `.includes` and quietly answers wrong; a number or an object answers
   * neither, and the raise takes the pane down before it has drawn anything —
   * with the bad value still in storage, so it does it again on the next open.
   */
  const notLists: [string, unknown][] = [
    ["a string", "one-box"],
    ["a number", 7],
    ["an object", { "one-box": true }],
    ["a boolean", true],
  ];

  for (const [what, value] of notLists) {
    it(`answers with an empty list when favourites is ${what}`, () => {
      const got = restored({ favourites: value as string[] }, {});
      expect(Array.isArray(got.favourites), "the pane reads this with .includes on its first draw").toBe(true);
      expect(got.favourites).toEqual([]);
    });

    it(`answers with an empty list when tags is ${what}`, () => {
      const got = restored({}, { tags: value as string[] });
      expect(Array.isArray(got.tags), "search.ts reads this with .every before anything is drawn").toBe(true);
      expect(got.tags).toEqual([]);
    });
  }

  it("empties recent and open the same way", () => {
    const got = restored({}, { recent: "one-box" as unknown as string[], open: 0 as unknown as string[] });
    expect(got.recent).toEqual([]);
    expect(got.open).toEqual([]);
  });

  it("keeps the ids in a list that is mostly good, and drops only what is not one", () => {
    // Five favourites and one number is five favourites, not none. Throwing the
    // list away over one bad entry would lose the user's stars to a typo.
    const got = restored({ favourites: ["one-box", 7, "marker", null, "stamp"] as unknown as string[] }, {});
    expect(got.favourites).toEqual(["one-box", "marker", "stamp"]);
  });
});
