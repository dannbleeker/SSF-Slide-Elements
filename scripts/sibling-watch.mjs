#!/usr/bin/env node
/**
 * Watch both sibling projects for findings nobody here has answered.
 *
 * Most of what this repo knows about the PowerPoint host was learned by
 * SSF-Charts over its real-host rounds and carried into SSF-Merge, and until
 * now it would arrive here by somebody happening to read those repos. That is
 * not a process; it is luck with a good afternoon attached. SSF-Merge measured
 * what the luck cost it: 44 hand-copied citations, five carrying a counter that
 * went stale the next time a round ran.
 *
 * So: look every week, automatically, and say only what is NEW.
 *
 * **`TRIAGED` is the load-bearing half.** Without it the sweep reports the same
 * seventy findings every Monday and is filtered within a month. With it the
 * report is precisely "here is something nobody here has looked at", and the
 * table doubles as the record of what was decided — which is the question a
 * reader actually has when they meet a finding referenced in a comment.
 *
 * Usage:
 *   node scripts/sibling-watch.mjs                  # fetch and report
 *   node scripts/sibling-watch.mjs --from dir/      # report from saved copies
 *   node scripts/sibling-watch.mjs --json           # machine-readable output
 *
 * Exit 0 when everything is answered, 3 when something is not, anything else
 * when the sweep itself broke. A broken run must never read as a quiet week.
 *
 * **Raw file reads only, never the GitHub API.** All three repositories are
 * public, so `raw.githubusercontent.com` answers without a token — which means
 * this runs in CI and in an agent session alike.
 */
import { readFileSync } from "node:fs";
import { join } from "node:path";
import { isMain } from "./is-main.mjs";

/**
 * Where each sibling's files are read from. The canonical repository names:
 * SSF-Charts was once called PowerChart, and the old name still redirects, but
 * a redirect is the thing that one day stops.
 */
export const RAW = {
  charts: "https://raw.githubusercontent.com/dannbleeker/SSF-Charts/main",
  merge: "https://raw.githubusercontent.com/dannbleeker/SSF-Merge/main",
};

/**
 * The siblings' curated tables, and nothing else.
 *
 * SSF-Charts' `CLAUDE.md` is the fullest record and the worst feed: thousands
 * of lines of prose that diffs into noise. Its keyed tables are small and
 * already worded for a machine to compare — they are what that project uses to
 * gate its own fake against a real host. SSF-Merge publishes no keyed table of
 * its own host answers (they are prose in its CLAUDE.md and sheets under its
 * docs/host-answers/), so what is watched there is its `TRIAGED` table: a
 * finding Merge has triaged that has no row here is worth a look, and a key
 * Merge dropped is worth knowing about.
 *
 * `repo` says where the file is fetched from; `space` says whose findings the
 * keys name (Merge's TRIAGED keys are Charts' findings, so both are `charts`
 * and one row answers a finding wherever it appears); `kind` is how the key is
 * spelled, or `self` when the key already carries its kind.
 *
 * `mayBeEmpty`: SSF-Charts' `PENDING_QUESTIONS` is empty by design between a
 * probe's commit and its answering round, and SSF-Merge's watcher has been red
 * on it since 2026-09-02 because an empty table parses as "unreadable". Here a
 * table that is PRESENT but parses to nothing reads as empty; an absent table
 * is still a broken sweep, for every source.
 */
export const SOURCES = [
  { repo: "charts", space: "charts", path: "scripts/office-js-watch.mjs", table: "KNOWN_ISSUES", kind: "issue" },
  { repo: "charts", space: "charts", path: "scripts/host-baseline.mjs", table: "FAKE_BASELINE", kind: "question" },
  { repo: "charts", space: "charts", path: "scripts/host-baseline.mjs", table: "KNOWN_DIVERGENCES", kind: "question" },
  { repo: "charts", space: "charts", path: "scripts/host-baseline.mjs", table: "UNSTABLE_ANSWERS", kind: "question" },
  {
    repo: "charts",
    space: "charts",
    path: "scripts/host-baseline.mjs",
    table: "PENDING_QUESTIONS",
    kind: "question",
    mayBeEmpty: true,
  },
  { repo: "merge", space: "charts", path: "scripts/sibling-watch.mjs", table: "TRIAGED", kind: "self" },
];

/**
 * The keys of one `export const NAME = { … }` table.
 *
 * A regex over two-space-indented keys rather than an import, because importing
 * would run the sibling's code — a weekly job that executes a file fetched over
 * the network is a supply chain, not a sweep. Both quoted and bare keys, since
 * the siblings use both; a QUOTED key may hold a colon, which is how SSF-Merge
 * spells its `TRIAGED` keys (`"issue:1650":`) and which the sibling's own
 * reader could not see — it read `issue` and stopped.
 *
 * Returns null when the table is not there at all, or when it parses to
 * nothing: a rename or a reindent upstream would otherwise report "nothing new"
 * forever, which is the failure this whole file exists to prevent. Whether an
 * empty table is a broken one is the caller's decision (`mayBeEmpty`).
 *
 * @param {string} source
 * @param {string} table
 * @returns {string[] | null}
 */
export function tableKeys(source, table) {
  const at = source.indexOf(`export const ${table}`);
  if (at < 0) return null;
  const rest = source.slice(at);
  const end = rest.search(/^\};/m);
  const body = end < 0 ? rest : rest.slice(0, end);
  const keys = [...body.matchAll(/^ {2}(?:"([A-Za-z0-9][A-Za-z0-9._:-]*)"|([A-Za-z0-9][A-Za-z0-9._-]*)):/gm)].map((m) =>
    String(m[1] ?? m[2]),
  );
  return keys.length === 0 ? null : keys;
}

/**
 * Whether a table is DECLARED in a source, whatever it holds.
 *
 * @param {string} source
 * @param {string} table
 * @returns {boolean}
 */
export function tableDeclared(source, table) {
  return source.includes(`export const ${table}`);
}

/**
 * The id a finding is triaged under.
 *
 * Namespaced by whose finding it is, never by where it was read: a Charts
 * finding read from Merge's table is the same finding, and one row answers it.
 *
 * @param {{space: string, kind: string}} source
 * @param {string} key
 */
export function idOf(source, key) {
  return source.kind === "self" ? `${source.space}:${key}` : `${source.space}:${source.kind}:${key}`;
}

/**
 * What this repo has answered about the siblings' findings.
 *
 * Every key carries its reason, and **"no exposure" is a real answer** — the
 * most common one worth writing down, because an untriaged finding is
 * indistinguishable from an unnoticed one.
 *
 * Seeded on 2026-09-08 from the first sweep's report, when this repo held no
 * host code at all, and **re-triaged row by row on 2026-09-11** against the
 * insert that has since shipped. Where SSF-Merge's verdict holds here by
 * construction — package route, one insert, no shape-level API — its reason is
 * kept. Four rows had promised a defence the code never built, and say so now
 * rather than describing a design that does not exist; a row that reads like a
 * description of this add-in and is not is worse than no row.
 * Keys are `charts:issue:N` and `charts:question:id`, the sibling's own
 * spelling under whose finding it is, so a rename there surfaces as a new
 * finding rather than silently matching nothing.
 */
export const TRIAGED = {
  "charts:issue:1650":
    "ADOPTED as doctrine (CLAUDE.md host rules), and in code since 2026-09-10 — a slide add whose sync never resolves though the slide lands. The insert is one `insertSlidesFromBase64`, and the deck DELTA is the evidence, never the absence of an error; re-triaged 2026-09-11 against the shipped insert, and against the removal, which is the same evidence rule applied once per slide: insert, count, delete, count, and stop at the first count that does not agree.",
  "charts:issue:2328":
    "NO EXPOSURE — slideMaster.shapes throws GeneralException on the web. Nothing here reads a master; a spliced slide carries its layout relationship inside the package, and the API is never asked.",
  "charts:issue:2699":
    "NO EXPOSURE — a blank slide that is only blank to the eye. NO EXPOSURE — nothing here inspects whether a slide is blank.",
  "charts:issue:2775":
    "RELEVANT — addTextBox deletes the SELECTED shape, web only. No exposure to the call: nothing here adds a text box. The CLASS matters: an insert lands while the user may have something selected, and SSF-Merge has a probe question (`insertWhileSelectedProbe`) asking whether a SLIDE insert survives a standing selection; measured here on 2026-09-11 for a standing SLIDE selection, which is what the pane always inserts against, and still unmeasured for a standing SHAPE selection; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:2172":
    "NO EXPOSURE — addGeometricShape refused on a completely blank slide. NO EXPOSURE — no shape is ever added through the API.",
  "charts:issue:2780":
    "NO EXPOSURE — a documented caveat with no code depending on it, in the sibling and here alike. NO EXPOSURE.",
  "charts:issue:2881":
    "NO EXPOSURE — complex SVG renders wrong through the picture path. NO EXPOSURE — nothing here inserts a picture.",
  "charts:issue:2903":
    "ADOPTED as doctrine (CLAUDE.md host rules), and in code since 2026-09-10 — a stale shape proxy answers `InvalidParam passed to GetItem(id)`. It is why anything this add-in needs to remember goes into the PACKAGE before the insert and never through a proxy afterwards; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:3014":
    "NO EXPOSURE — powerPoint's API has no grouping story. Re-triaged 2026-09-11 against the shipped pane, and the wording it replaced (\"no shape-level work at all\") had stopped being true: the splice DOES group an element's shapes, and the preview card reads what a slide holds. Both happen in the PACKAGE, in `<p:grpSp>` markup and in `<a:xfrm>` on a parsed slide; the API's grouping story is still never asked for, which is what makes this no exposure.",
  "charts:issue:3083":
    "NO EXPOSURE — setSelectedShapes([]) does not clear the selection on the web. NO EXPOSURE — this add-in never calls `setSelectedShapes`. The one selection WRITE it makes is `setSelectedSlides`, for the jump (2026-09-12), on the sibling's dated ladder evidence and read back on every click; that call is not the one this issue is about.",
  "charts:issue:3269":
    "NO EXPOSURE — office.js cannot read speaker notes at all. An element is spliced onto a slide whose notes page is untouched, inside the package; the API gap is real and never reached for.",
  "charts:issue:3309": "NO EXPOSURE — sVG cannot be read back out of a shape. NO EXPOSURE.",
  "charts:issue:3698":
    "RELEVANT — a picture cannot be inserted while a shape is selected, and setSelectedShapes([]) may never resolve. No exposure to the picture half; the selection half is the same class as #2775: this add-in inserts SLIDES, which is neither case; inserts against a standing SLIDE selection were measured safe here on 2026-09-11, and a standing SHAPE selection is still unmeasured; re-triaged 2026-09-11 against the shipped insert. `setSelectedShapes` is still never called; the jump's `setSelectedSlides` (2026-09-12) is a different call, adopted on the sibling's ladder evidence and read back on every click (docs/SIBLING.md).",
  "charts:issue:3826":
    "NO EXPOSURE — a freshly-added slide's layout shapes throw GeneralException. NO EXPOSURE — nothing here reads a slide's layout through the API.",
  "charts:issue:4272":
    "RELEVANT — a collection load of more than ~50 items answers short. Re-triaged 2026-09-11: the paging this row promised was NEVER BUILT, and the code shipped with three plain collection loads. What guards it instead is a completeness check — `slides.getCount()` goes in the same batch as the collection load, and an index is refused outright when the list and the count disagree, because both callers turn the list into an index and the removal that follows an insert is positional; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:4906":
    "NO EXPOSURE — slideLayout.shapes throws on decks built from a custom template. NO EXPOSURE — see #3826.",
  "charts:issue:5455":
    "NO EXPOSURE — generalException reading ParagraphFormat.horizontalAlignment. NO EXPOSURE — text is replaced in the package, never through a text range.",
  "charts:issue:6079":
    "RELEVANT — PowerPoint on the WEB uppercases tag keys internally and then requires the uppercased spelling to read them back. Re-triaged 2026-09-11: it writes two now, `SSF_SLIDE_ELEMENT` and `SSF_SLIDE_ELEMENTS_CATALOGUE`, both uppercase from the first day as this row asked; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:2474":
    "RELEVANT — `SlideRange.id` lacks the `#XYZ` suffix the deck's own list carries. Whatever names the slide the user is on must match by prefix and refuse two matches rather than guess; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:3565":
    "NO EXPOSURE — context.sync taking progressively longer every run. NO EXPOSURE, and the sibling's own note says why: it is WORD FOR MAC, not PowerPoint web, so it is not evidence about this host either.",
  "charts:issue:6867":
    "RELEVANT — `Slide.exportAsBase64` omits modern comments and `ppt/authors.xml`, and SSF-Merge, which clones from the presentation-level export, has a probe question open on whether that call drops the same parts (unanswered as of 2026-09-08). This DECIDED the read: the probe measured the same loss on the web on 2026-09-10, so `getFileAsync` is what this add-in uses and `exportAsBase64Presentation` is deliberately not called; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:6658":
    'RELEVANT, and it is about the SUBMISSION rather than the runtime — triaged 2026-09-16. There is no manifest element that declares which HOSTS an add-in supports: Partner Center derives the Packages list from `<Requirements>`, and narrowing that block to force a host out fails package validation outright with "No Supported Office Products". The exposure here is the MIRROR of the sibling\'s, which wanted PowerPoint on the web off its list: this add-in intends to support all four hosts and has measured two, Mac and iPad having no answer sheet (`docs/DESIGN.md` section 9) and the validators\' report being the first measurement for both. This manifest carries NO `<Requirements>` at all, deliberately — the floor is checked at runtime by `checkFloor` — so the Packages tab will list every host PowerPoint runs on, which is what is wanted and also what leaves no lever if a validator finds a defect on one of the two unmeasured ones. THE TRAP THIS ROW EXISTS TO PREVENT: the obvious response to such a report is "add a `<Requirements>` block so iPad drops off the list", and that is precisely the workaround this issue records FAILING — it would turn one host\'s defect into a package with no supported products at all. The answer is to fix it, or to withdraw that host in Partner Center; never a `<Requirements>` edit.',
  "charts:issue:3784":
    'RELEVANT, and the reason changed under it — re-verdicted 2026-09-12. Shape TAGS are lost when a shape is cut and pasted on PowerPoint web. This row used to say nothing written onto a shape may be something a later step depends on finding, and since #48 two shipped features depend on exactly that: "Used in this deck" and "Remove from N slides" both find their shapes through `readShapeTags` (`docs/DESIGN.md` section 6). So the exposure is real and is DOCUMENTED rather than guarded, which is the same decision both siblings took and the same one `docs/MANUAL.md` carries: a cut-and-pasted element stops being listed and stops being removable, and no read can tell that from a shape the user drew. Not detectable, so not guarded.',
  "charts:issue:6266":
    "NO EXPOSURE — getImageAsBase64 differs between Mac and Windows for content add-ins. NO EXPOSURE — nothing here rasterises anything.",
  "charts:issue:6498":
    "RELEVANT — shapes inserted on the web may appear in the slide PREVIEW but not the main view without a refresh. A support answer rather than a defect to fix: a user reporting that an element is missing may be seeing this, and the deck delta will say it landed; re-triaged 2026-09-11 against the shipped insert.",
  "charts:issue:5022":
    "NO EXPOSURE — context.sync runs indefinitely when shapes are re-read after an image insert. NO EXPOSURE — no image inserts and no shape re-reads.",
  "charts:issue:5101":
    "NO EXPOSURE — a placeholder keeps `type: Placeholder` when reused. Re-triaged 2026-09-11: this add-in DOES read placeholder types now — the splice drops the empty ghosts it lands over, and the preview card leaves them out of what a slide holds — but it reads them out of `<p:ph type>` in the file, never from a shape proxy. The defect is in what the API answers, and the API is not asked.",
  "charts:issue:5264":
    "NO EXPOSURE — a part of the object model Office.js cannot reach. NO EXPOSURE — recorded as a limitation on both sides.",
  "charts:issue:5849":
    "NO EXPOSURE — shape.group throws GeneralException. No grouping THROUGH THE API: an element's shapes are grouped in the package, in markup, before the host ever sees them (re-triaged 2026-09-11).",
  "charts:issue:5896": "NO EXPOSURE — reported alongside another SVG defect. NO EXPOSURE.",
  "charts:issue:6363":
    'RELEVANT — `PowerPoint.run`\'s batching fails to load properties reliably after `context.sync()`, web only. Re-triaged 2026-09-11: the deck read does NOT do that. One `PowerPoint.run`, one `load("items/id")` and one `getCount()` queued before a single `context.sync()`, both read after it, and no property loaded across a proxy that outlived a sync; re-triaged 2026-09-11 against the shipped insert.',
  "charts:issue:2714": "NO EXPOSURE — setSelectedDataAsync converts points to pixels. NO EXPOSURE — never called.",
  "charts:question:getcount-populates-same-sync":
    "RELEVANT — a host whose count is right while the list is empty. Re-triaged 2026-09-11: the deck read DOES do a collection load, and this finding is the reason the scalar count goes in the same batch and wins. A list shorter than the count is refused rather than indexed; re-triaged 2026-09-11 against the shipped insert.",
  "charts:question:getitemat-past-end":
    "RELEVANT — Re-triaged 2026-09-11: no paging was built, so what is left is the removal, which is positional and steps past the end if the deck moved; what the host does there bounds it; re-triaged 2026-09-11 against the shipped insert.",
  "charts:question:which-end-a-short-read-drops":
    "RELEVANT — office-js#4272 again: a short read that is not a prefix makes a slide NUMBER wrong rather than merely a list shorter, and this add-in addresses the slide the user is on by position; re-triaged 2026-09-11 against the shipped insert.",
  "charts:question:how-many-collection-reads-a-context-survives":
    "RELEVANT — Re-triaged 2026-09-11: there is no paging, so the question is smaller than it was. One `PowerPoint.run` per read and one collection load inside it, so no context accumulates reads either way; re-triaged 2026-09-11 against the shipped insert.",
  "charts:question:delete-then-lookup":
    "ADOPTED as doctrine (CLAUDE.md host rules), and in code since 2026-09-10 — the replaced slide is removed by position, highest index first, and the deck is re-counted rather than the call believed; whether a deleted slide still resolves is exactly what made by-id clean-up unsafe; re-triaged 2026-09-11 against the shipped insert, and again the same day against 'Remove from N slides', which is a SECOND caller of the same positional delete and runs it once per slide. Each cycle is counted back before the next starts, and the first count that does not agree stops the run.",
  "charts:question:scratch-slides-returned":
    "ADOPTED as doctrine (CLAUDE.md host rules), and in code since 2026-09-10 — a sibling's by-id clean-up left 45 blank slides; any removal here is positional and clamped; re-triaged 2026-09-11 against the shipped insert and against 'Remove from N slides'. That one can leave a deck half-changed by design rather than by accident: it stops at the first cycle the deck's own size does not confirm and reports how far it got, which is the opposite failure to 45 slides nobody asked for. Read again on 2026-09-12 against the shared-part carry of #54, which gives it a second edge: a picture is now carried ONCE and pointed at by every later insert of the same element, so a removal that swept what its shapes referenced would take a part other elements are still using. It sweeps nothing — the tag parts and pictures are left as orphans by design (`docs/DESIGN.md` section 6) — and that decision, made before the parts were shared, is what keeps this safe now that they are.",
  "charts:question:shapes-by-index-vs-items":
    'RELEVANT, and the row before this one was wrong — corrected 2026-09-12. It said "a collection this add-in never loads", and `selectedShape` in `src/office/powerpoint.ts` loads one: `getSelectedShapes()` then `load("items/left,items/top,items/width,items/height")`, for an element that lands at the cursor. What saves it is not that the read does not happen but that only `items[0]` is used and a selection is rarely near the ~50 the ceiling is about: a short read that still carries item 0 is the same answer, and one that carries none is the documented fallback, the slide centre (`docs/DESIGN.md` section 5). Most shape reads here are still out of the PACKAGE — the harvest, the removal, the preview card\u2019s grey boxes — and none of those go near `slide.shapes`.',
  "charts:question:creationid-on-fresh-shape":
    "NO EXPOSURE — a shape's creation id read back through the API. A spliced slide keeps the creation ids its markup carries, and nothing asks the host for one.",
  "charts:question:creationid-survives-a-sync": "NO EXPOSURE — see `creationid-on-fresh-shape`.",
  "charts:question:creationid-survives-grouping":
    "NO EXPOSURE — see `creationid-on-fresh-shape`; there is no grouping here either.",
  "charts:question:load-isnullobject-populates":
    "NO EXPOSURE — this add-in will never call `getItemOrNullObject`. Slides are reached by `getItemAt`, which is a different code path.",
  "charts:question:load-id-populates-isnullobject": "NO EXPOSURE — see `load-isnullobject-populates`.",
  "charts:question:getitemornullobject-missing": "NO EXPOSURE — see `load-isnullobject-populates`.",
  "charts:question:shape-add-fresh-slide-proxy": "NO EXPOSURE — adds a shape to a slide proxy. No shape work here.",
  "charts:question:shape-add-held-slide-proxy":
    "NO EXPOSURE — see `shape-add-fresh-slide-proxy`. Also in UNSTABLE_ANSWERS, so nothing may be built on its answer in either repo.",
  "charts:question:shape-add-held-slide-proxy-again": "NO EXPOSURE — the partner of `shape-add-held-slide-proxy`.",
  "charts:question:shape-resolve-held-slide-proxy": "NO EXPOSURE — resolving a held shape proxy.",
  "charts:question:shape-add-fresh-getitem-slide": "NO EXPOSURE — see `shape-add-fresh-slide-proxy`.",
  "charts:question:shape-add-positional-slide-proxy": "NO EXPOSURE — see `shape-add-fresh-slide-proxy`.",
  "charts:question:shape-proxy-survives-one-sync":
    "NO EXPOSURE — no proxy is held across a sync here; an insert holds only slide indices.",
  "charts:question:shapes-items-count-honest":
    "RELEVANT, bounded — corrected 2026-09-12 with `shapes-by-index-vs-items`, which this row inherited its false premise from. The one shape collection this add-in loads is `getSelectedShapes` in `selectedShape`, and it reads `items[0]` alone, so an honest count is not something any decision here turns on. The SLIDE collection is where a short read costs a wrong index, and that is `issue:4272`'s.",
  "charts:question:shapes-items-via-positional-slide":
    "RELEVANT, bounded — see `shapes-items-count-honest`, corrected with it on 2026-09-12. Reaching a shape collection through a positionally-read slide is not what `selectedShape` does — it asks the presentation for the selection — so this row's exact shape is still untouched, and it is no longer true that no shape collection is loaded at all.",
  "charts:question:tags-add-same-key-twice":
    'NO EXPOSURE to the API question. The package equivalent is real: an insert writes TWO keys onto the shapes it lands — `SSF_SLIDE_ELEMENT` and `SSF_SLIDE_ELEMENTS_CATALOGUE` (`src/core/splice/splice.ts`) — into the next free `tagN` rather than over `tag1.xml`, which would destroy another tool\'s tags (`src/core/pptx/tags.ts`). Corrected 2026-09-12: this row said "it writes one now" while `issue:6079` said two on the same day, and two is right.',
  "charts:question:tags-on-fresh-shape":
    "NO EXPOSURE — tags are written into the package, never onto a shape through the API.",
  "charts:question:tag-through-refetched-shape": "NO EXPOSURE — see `tags-on-fresh-shape`.",
  "charts:question:how-many-syncs-a-creation-handle-survives":
    "NO EXPOSURE — no handle from a creation call is ever held here; an insert returns nothing we keep.",
  "charts:question:collection-read-poisons-the-creation-handle":
    "NO EXPOSURE — see `how-many-syncs-a-creation-handle-survives`.",
  "charts:question:does-a-failed-group-poison-the-tag": "NO EXPOSURE — no grouping.",
  "charts:question:addgroup-returns-usable": "NO EXPOSURE — no grouping.",
  "charts:question:group-children-via-getcount": "NO EXPOSURE — no grouping.",
  "charts:question:group-reports-its-children": "NO EXPOSURE — no grouping.",
  "charts:question:group-of-existing-shape-readable": "NO EXPOSURE — no grouping.",
  "charts:question:binding-names-shape-later":
    "NO EXPOSURE — bindings as a route around id refusals, REJECTED on a sibling's evidence: the host rejects the batch carrying the binding, with a control arm proving it was the binding. Nothing here binds.",
  "charts:question:picture-then-shape-read": "NO EXPOSURE — no picture inserts.",
  "charts:question:slide-layout-readable": "NO EXPOSURE — nothing here reads a layout through the API.",
  "charts:question:layouts-readable": "NO EXPOSURE — see `slide-layout-readable`.",
  "charts:question:untrack-available":
    "NO EXPOSURE — an insert holds a handful of proxies for one batch, so there is nothing to untrack. A sibling measured it unavailable on this host anyway.",
  "charts:question:untrack-available-on-shape": "NO EXPOSURE — see `untrack-available`.",
  "charts:issue:6329":
    "RELEVANT — PowerPoint on the web forces a full presentation save on every `context.sync()`, read-only syncs included. Every host call this add-in makes is a sync, so they stay few and batched; re-triaged 2026-09-11 against the shipped insert.",
  "charts:question:rotation-keeps-the-unrotated-box":
    "NO EXPOSURE — what the API reports as a rotated shape's box. Nothing here reads a shape through the API; an element arrives as slide markup in the package.",
  "charts:question:named-preset-resolves":
    "NO EXPOSURE — whether a geometric preset name resolves when drawn through the API. Nothing here draws through the shape collection.",
  "charts:issue:6183":
    "NO EXPOSURE — PowerPoint on the web applies `left` and not `top` when both are set on a shape in one sync. Nothing here moves a shape through the API; an element's position is written into `<a:xfrm>` in the package before the insert. Triaged 2026-12-15.",
  "charts:issue:6948":
    "NO EXPOSURE — `customXmlParts.getByNamespace(...).getItemOrNullObject` throws for a missing id on desktop. Nothing in `src/` calls `customXmlParts` or any `getItemOrNullObject`; the add-in's metadata is tag parts in the package. Checked 2026-12-15.",
  "charts:issue:4121":
    "NO EXPOSURE — `addLine` comes out bent when given a zero height or width. No line, and no shape of any kind, is added through the API here. Triaged 2026-12-15.",
  "charts:issue:4222":
    "RELEVANT, bounded — `getSelectedShapes()` sometimes answers an EMPTY array while a shape is selected, web and desktop. `selectedShape` in `src/office/powerpoint.ts` calls it, for an element that lands at the cursor, and an empty answer there is indistinguishable from nothing selected. It falls back to the slide centre, which is the documented answer for no selection (`docs/DESIGN.md` section 5): the element lands, in the wrong place, and the user can move it. No retry is added on the strength of a closed issue. Triaged 2026-12-15.",
  "charts:issue:3552":
    'RELEVANT, contained — `setSelectedSlides` throws when the NOTES pane holds the selection, desktop only. `selectSlide` (the jump in "Used in this deck") is the one caller, and its comment already cites this issue: a raise is the `error` branch, and `jumpOutcome` claims a jump only when the selection read back names the slide. Probe question 7 measured the call on Windows on 2026-09-14 without the notes pane focused, so this case is still unmeasured here. Triaged 2026-12-15.',
  "charts:issue:3715":
    "NO EXPOSURE on the path taken — `insertSlidesFromBase64` loses centre alignment on inserted text boxes, but the repro passes `UseDestinationTheme` and `insertPackage` passes `KeepSourceFormatting`. If that argument is ever changed, this issue is the cost. Checked 2026-12-15.",
  "charts:issue:6130":
    "NO EXPOSURE — PowerPoint table cells read back no fill or border colour through the API. The harvest reads table columns out of the deck's markup (`src/core/catalogue`), and nothing reads a table through the API. Triaged 2026-12-15.",
  "charts:issue:6933":
    "NO EXPOSURE — setting `font.color` or `font.underline` does not visually override hyperlink theme formatting (desktop). Nothing here writes font properties through the API; an element's runs are copied into the package as authored. Triaged 2026-12-15.",
  "charts:issue:4988":
    "NO EXPOSURE — Excel table creation slows down while heavy workbooks are open. EXCEL, not PowerPoint; it reaches the sibling's sweep on a shared search term.",
  "charts:issue:5537":
    "NO EXPOSURE — `Document.insertFileFromBase64()` strips web extension settings, WORD ON MAC. This add-in calls `Presentation.insertSlidesFromBase64`, a different method on a different host, and stores nothing in document settings.",
  "charts:issue:6237":
    "NO EXPOSURE — loading the tags of a DATE PLACEHOLDER throws `InvalidParam passed to GetItem(id)` on the web. Nothing here reads tags through the API: `readShapeTags` (`src/core/pptx/tags.ts`) reads `<p:custDataLst>` and the `ppt/tags` parts out of the package `getFileAsync` returned, so a placeholder's tags are never asked of the host. Checked 2026-12-15.",
  "charts:issue:6195":
    "NO EXPOSURE — `Table.mergeCells` and `TableCell.resize` behave unlike the documentation. No table is created or changed through the API here; see `issue:6130`.",
  "charts:issue:6129":
    "NO EXPOSURE — TextRuns inside PowerPoint table cells are read-only through the API. No table cell text is written through the API here; see `issue:6130`.",
  "charts:issue:6906":
    "NO EXPOSURE — `Shape.textFrame` throws for table shapes, and table cell text cannot be reached. Nothing in `src/` calls `textFrame`. Checked 2026-12-15.",
  "charts:issue:6891":
    "RELEVANT, harmless by construction — `insertSlidesFromBase64` does not preserve the source theme or fonts when called from an add-in (closed; thread unread). The package handed back is the user's OWN deck as `getFileAsync` read it, reduced to one slide, so its theme and masters are the destination's; `insertPackage` passes `KeepSourceFormatting`. The library elements' runs are spliced into that slide and resolve against the user's theme on purpose. REOPEN if the thread shows explicit run-level fonts being dropped. Triaged 2026-12-15.",
  "charts:issue:6740":
    "RELEVANT — PowerPoint Online: `context.sync()` on read-only operations triggers autosave. The independent duplicate of `issue:6329`, which is the row to read: same mechanism, same exposure, nothing separate to do. Triaged 2026-12-15.",
  "charts:issue:6414":
    "NO EXPOSURE — Windows versus Mac performance discrepancy around `getItemOrNullObject` (closed; title only). Nothing in `src/` calls any `getItemOrNullObject`. Mac has no answer sheet here, so Mac timing in general is unmeasured, not ruled out (`docs/DESIGN.md` section 9). Triaged 2026-12-15.",
  "charts:issue:7015":
    "NO EXPOSURE for the product — on the web, `context.sync()` never settles after `exportAsBase64Presentation()` on decks of about 4MB and up. The add-in deliberately reads with `getFileAsync` and never calls `exportAsBase64Presentation` (`issue:6867`). The probe's question 4 arm does call it, on the small `template/probe-comments.pptx`; pointed at a big deck it could hang, and the arm is bounded. Checked 2026-12-15.",
  "charts:issue:7040":
    "NO EXPOSURE — `presentation.customXmlParts` omits parts not referenced from `p:custDataLst`. This add-in reads and writes no custom XML part through the API; its metadata is tag parts in `ppt/tags/tagN.xml`, related from the shapes' `custDataLst` in the package. Checked 2026-12-15.",
  "charts:issue:7049":
    "NO EXPOSURE — on the web, when one `context.sync()` changes several slides only the last is redrawn. Every sync here that changes the deck changes ONE slide: `insertPackage` inserts a one-slide package and `removeSlideAt` deletes one slide, each in its own `PowerPoint.run`, and a run over N slides is N such cycles. A stale view would be `issue:6498`'s support answer. Checked 2026-12-15.",
  "charts:issue:7098":
    "NO EXPOSURE — on the web, `setSelectedShapes` hangs when moving the selection to another shape. This add-in never calls `setSelectedShapes` (CLAUDE.md host rules); see `issue:3083`. Triaged 2026-12-15.",
  "charts:issue:7111":
    'RELEVANT, bounded — on the web, `setSelectedSlides()` can leave `context.sync()` pending with an internal "SlideType is none" error (open; title only). `selectSlide` is the one caller, for the jump in "Used in this deck", and it runs under `withTimeout` at `BUDGET.read`: a hang costs the budget and the jump is reported as the host not saying where it is, never as moved (`src/host/jump.ts`). Probe question 7 did not see it on the web on 2026-09-14 (998 ms and 1,146 ms). Triaged 2026-12-15.',
  "charts:question:group-members-report-geometry":
    "NO EXPOSURE — whether the members of a group, read back through the API, report their own position and size. The splice groups an element's shapes in `<p:grpSp>` markup in the package, and nothing reads a shape's geometry through the API except `selectedShape`, which reads the selection's first item, not a group's members.",
};

/**
 * The closed vocabulary every `TRIAGED` reason opens with.
 *
 * A prefix rather than prose, because something has to be able to ASK which
 * findings we acted on. `docs/SIBLING.md` is the human record and it can fall
 * behind this table silently; `test/sibling.test.ts` asserts the ledger
 * mentions every finding that is not NO EXPOSURE.
 */
export const VERDICTS = ["NO EXPOSURE", "ADOPTED", "RELEVANT"];

/** @param {unknown} reason */
export function verdictOf(reason) {
  return VERDICTS.find((v) => typeof reason === "string" && reason.startsWith(v));
}

/**
 * Findings present upstream with no row in `TRIAGED`.
 *
 * @param {{source: {repo: string, space: string, table: string, kind: string}, keys: string[]}[]} tables
 * @param {Record<string, string>} [triaged]
 */
export function untriaged(tables, triaged = TRIAGED) {
  /** @type {Map<string, {id: string, space: string, kind: string, key: string, tables: string[]}>} */
  const seen = new Map();
  for (const { source, keys } of tables) {
    for (const key of keys) {
      const id = idOf(source, key);
      if (Object.prototype.hasOwnProperty.call(triaged, id)) continue;
      const where = `${source.repo}/${source.table}`;
      const hit = seen.get(id);
      if (hit) hit.tables.push(where);
      else
        seen.set(id, {
          id,
          space: source.space,
          kind: source.kind === "self" ? key.split(":")[0] : source.kind,
          key,
          tables: [where],
        });
    }
  }
  return [...seen.values()];
}

/**
 * Every table, from whatever `read` hands back for a repo and a path.
 *
 * @param {(repo: string, path: string) => string} read
 */
export function tablesFrom(read) {
  /** @type {Map<string, string>} */
  const cache = new Map();
  const out = [];
  for (const source of SOURCES) {
    const cacheKey = `${source.repo}/${source.path}`;
    if (!cache.has(cacheKey)) cache.set(cacheKey, read(source.repo, source.path));
    const text = cache.get(cacheKey);
    let keys = tableKeys(text, source.table);
    if (keys === null) {
      if (source.mayBeEmpty && tableDeclared(text, source.table)) keys = [];
      else
        throw new Error(
          `${cacheKey}: no keys read from ${source.table} — it was renamed, moved, emptied or reformatted upstream. ` +
            `A sweep that cannot read the table must say so rather than report a quiet week.`,
        );
    }
    out.push({ source, keys });
  }
  return out;
}

function report(found) {
  if (!found.length) return "Nothing new: every finding in the siblings' curated tables has a row in `TRIAGED`.\n";
  const issues = found.filter((f) => f.kind === "issue");
  const questions = found.filter((f) => f.kind !== "issue");
  const lines = [
    "## Sibling findings nobody here has answered",
    "",
    "Each needs a row in `TRIAGED` in `scripts/sibling-watch.mjs` and, unless it is",
    "no exposure, a line in `docs/SIBLING.md`. **“No exposure” is a real answer** —",
    "say it rather than leaving the row out, or this comes back next Monday looking",
    "identical.",
    "",
  ];
  if (issues.length) {
    lines.push(`### office-js issues (${issues.length})`, "");
    for (const f of issues) {
      const n = f.key.replace(/^issue:/, "");
      lines.push(`- [#${n}](https://github.com/OfficeDev/office-js/issues/${n}) — ${f.tables.join(", ")}`);
    }
    lines.push("");
  }
  if (questions.length) {
    lines.push(`### Host questions (${questions.length})`, "");
    for (const f of questions) lines.push(`- \`${f.id}\` — ${f.tables.join(", ")}`);
    lines.push("");
  }
  return lines.join("\n");
}

async function main(argv) {
  const json = argv.includes("--json");
  const fromAt = argv.indexOf("--from");
  const dir = fromAt >= 0 ? argv[fromAt + 1] : undefined;
  const read = dir
    ? (repo, path) => readFileSync(join(dir, repo, String(path.split("/").pop())), "utf8")
    : await (async () => {
        const bodies = new Map();
        for (const source of SOURCES) {
          const key = `${source.repo}/${source.path}`;
          if (bodies.has(key)) continue;
          const res = await fetch(`${RAW[source.repo]}/${source.path}`);
          if (!res.ok) throw new Error(`${key}: the sibling repo answered ${res.status}`);
          bodies.set(key, await res.text());
        }
        return (repo, path) => String(bodies.get(`${repo}/${path}`));
      })();

  const tables = tablesFrom(read);
  const found = untriaged(tables);
  process.stdout.write(
    json
      ? `${JSON.stringify({ found, tables: tables.map((t) => ({ ...t.source, keys: t.keys.length })) }, null, 2)}\n`
      : report(found),
  );
  return found.length ? 3 : 0;
}

if (isMain(import.meta.url)) {
  main(process.argv.slice(2)).then(
    (code) => process.exit(code),
    (err) => {
      process.stderr.write(`sibling-watch: ${err instanceof Error ? err.message : String(err)}\n`);
      process.exit(1);
    },
  );
}
