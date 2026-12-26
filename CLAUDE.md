# How to answer in this project

**Be short. Give one order at a time.**

- No long explanations, no lists of 20 tasks, no "here are the trade-offs".
- Give the single next action. Wait for the result. Then give the next one.
- State findings in one or two sentences. Details only if asked.
- Never dump a multi-phase plan. The user does not want a roadmap, they want the next step.
- If a number or config is wrong, say what's wrong and what to change. Nothing else.

# TableSearch

A **free, open-source Power BI custom visual**: a table with **a search box under every column
header**. Click a header to sort, type to filter that column, click rows to cross-filter the
report.

MIT licensed, public at <https://github.com/francesco1119/TableSearch>, and to be listed free on
AppSource so it can be installed from Power BI's *Get more visuals*.

## Identity — do not change these

| | |
| --- | --- |
| Product name | **TableSearch** |
| Visual GUID | `TableSearch` |
| Visual class | `TableSearchVisual` (`src/visual.ts`) |
| Settings class | `TableSearchSettings` (`src/settings.ts`) |
| Artifact | `dist/TableSearch.1.3.11.0.pbiviz` |

⚠️ **The GUID is permanent.** `pbiviz` derives the output filename from `guid` + `version`, and
Power BI binds reports to the GUID. Changing it after release breaks every report already using the
visual. It was generated fresh for this project — the clone's original
(`lineuppowerbiE314DAA0C5D64CB288D237BF5C4CA3CD`, Samuel Gratzl's) has been replaced.
Shortened on 2026-11-17 from `TableSearch3D804BA6046746D3AED3E1E1C4BD3370` to `TableSearch` (before any
AppSource listing): the long GUID appears twice in a PBIP's CustomVisuals path and pushed it past Power BI
Desktop's 256-char limit. Reports using the old GUID need the visual re-imported. Check Partner Center
accepts the new GUID on resubmission.

**Do not rename it "TableSorter".** That name was considered and rejected: **jQuery tablesorter**
is a well-known library under exactly it — an AppSource rejection risk on confusing similarity,
and a dead end for trademarking. "TableSearch" clears that. It is still descriptive, so weak to
trademark, but that was accepted.

## Publishing to AppSource

- **Listing is free; certification is separate and optional.** You only need certification for
  the visual to render in Power BI Service exports and email subscriptions. It is the stricter
  track: source review, and **no network calls at all**.
- Submission runs through Partner Center (<https://partner.microsoft.com/dashboard>) and needs a
  verified identity — **start that early, it takes days**. Guide:
  <https://learn.microsoft.com/en-us/power-bi/developer/visuals/office-store>.
- The listing still needs one **1366×768 screenshot**. `PRIVACY.md` and `TERMS.md` cover the
  privacy-policy and terms-of-use URLs; `supportUrl` and the 300×300 icon are done.
- AppSource has no payment mechanism for visuals, which is moot here — nothing is being sold.

## Provenance and licence

The visual is **original code**. It started from the archived **`lineupjs/lineup_powerbi`**
wrapper (MIT, Copyright © Samuel Gratzl) around **LineUp.js**, and that engine was dropped once
the product's actual shape was clear (see *Why LineUp was dropped*). No LineUp code remains; the
dataView handling in `src/visual.ts` still owes its shape to that wrapper, so the attribution is
kept there and in `LICENSE`.

## Why LineUp was dropped

LineUp.js was never out of date — 4.18, actively maintained. It was the wrong tool. LineUp is an
opinionated ranking workbench, and nearly every requirement turned out to be the suppression of
one of its features: the sort shortcut arrows, the type icon, Clone / Rename / Delete, the Rank,
Selections and Aggregate Groups support columns, the "filter rows containing missing values"
checkbox, the contains/exact/regex accordion. Stacked and weighted columns — the one thing that
would have justified the engine — are **not** a selling point for this product.

Two of its behaviours were outright blockers:

- **The filter widget ate your typing.** `RenderColumn.updateHeader` answers a filter change by
  calling `summary.remove()` and appending a freshly built summary, destroying the input the user
  is typing into. Typing "Navigant" filtered on "na".
- **It was slow.** That widget calls `summaryStringStats` — a full column scan to build an
  autocomplete datalist — and since a filter change rebuilds *every* header, that ran for every
  column on every keystroke, holding LineUp's busy flag and the wait cursor.

Both were worked around before the rewrite. The rewrite removed the need for the workarounds.

# State: working, published, AppSource certification "Attention needed" — fixing

Verified working in Power BI Desktop on 19 Sep 2026: renders, filters per column, sorts on header
click, cross-filters the report on row click, and the format pane applies. Published to GitHub.
Not yet listed on AppSource. Bundle: **34 KB of JS**, down from 769 KB under LineUp.

**CSS trap:** in powerbi-visuals-tools 7 the `style` field in `pbiviz.json` is *not* a webpack
entry point — it is ignored, and the package ships with an empty `css` content field, so the
visual renders as unstyled DOM. The LESS must be imported from the source:
`import '../style/style.less';` in `src/visual.ts`. That is how Microsoft's own template does it.

## The code

Three source files, no framework.

- **`src/table.ts`** — the whole widget. Header of label + filter box per column, click-to-sort
  (asc → desc → none), case-insensitive *contains* filter per column, virtualised body, click and
  ctrl-click row selection, drag-a-header to reorder columns, right-click for a context menu,
  default tooltips on row hover, arrow-key/Enter row navigation, and a totals row. Structural
  rule: **filtering and sorting repaint only the body, never the header**, which is what made
  LineUp's version unusable. Column order is a separate `order: number[]` permutation over
  `columns`/filters/sort, so dragging never disturbs which column a filter or sort is bound to —
  those stay indexed to `columns`, not to display position. A cell honours the model's format
  string (currency, percent, custom date formats) via `powerbi-visuals-utils-formattingutils`'
  `valueFormatter`, one instance per column cached in a `WeakMap` keyed by the column object so it
  invalidates automatically when the field well changes. A column tagged Web URL renders as a
  link (or, with "Show links as icon" on, a small inline SVG chain icon, built via
  `createElementNS` rather than `innerHTML` — the certification-relevant
  `powerbi-visuals/no-inner-outer-html` lint rule rejects the latter even for a static string);
  Image URL renders as an `<img>` thumbnail — the one feature that fetches an external resource
  per cell, worth calling out explicitly in certification notes. Column widths: `columnWidths` is
  the natural width per column — auto-fit (from a canvas-measured header label and a 200-row value
  sample, special-cased small for an icon-mode URL column or an image column) unless the user has
  dragged that column, in which case it's pinned in `manualWidths` keyed by label so it survives a
  data refresh. `renderWidths`, recomputed on every layout, is `columnWidths` with any leftover
  container width stretched proportionally across the non-manual columns, so the table fills the
  visual instead of leaving a bare gap; a manually-sized column never stretches.
- **`src/visual.ts`** — Power BI only. Selection IDs via
  `createSelectionIdBuilder().withCategory(category, i)`, two-way cross-filtering with an
  `applyingSelection` guard, `fetchMoreData` paging against `dataView.metadata.segment`,
  field-well sort, a resize fast-path that skips re-extraction, a context-menu bridge (right-click
  on a row calls `showContextMenu` with that row's selection id, right-click on a column header
  with an id built via `withMeasure(queryName)` — the same `queryName` the Cell elements card
  selects on, so the host's menu offers conditional formatting for that column), and a tooltip
  bridge (`host.tooltipService.show`/`.move`/`.hide`, tracking the hovered row so a second move
  within the same row repositions instead of re-showing).
- **`src/settings.ts`** — the format pane, via `powerbi-visuals-utils-formattingmodel`. Four
  cards: Table (row height, text size, alternate shading, show totals row, show links as icon —
  column widths themselves are not a format-pane setting; they live only in the table's own
  drag-to-resize state), Column search (show/hide), Cell elements (per-column background/font colour;
  with the *fx* button, which the maintainer requires. Power BI evaluates *fx* rules only for a
  `categorical` mapping: with `table` it returned no colours at all (recorded in Desktop on
  2026-12-16), so `toTable` in `visual.ts` rebuilds rows from categorical data; confirmed working
  in Desktop the same day. Do not go back to a `table` mapping. Built-in colour rules were tried
  in 1.3.6.0 and rejected; do not add them back. A saved *fx* rule can make the host return an
  extra column with no role, which `fieldWellColumns` in `visual.ts` drops. The field well's own
  right-click menu is hardcoded to native visuals and never offers conditional formatting to
  custom ones), Colors (header, text, grid, selected row). Every `name` here must match an entry
  under `objects` in `capabilities.json` exactly, or the pane drops the slice without complaint.
  Colours and text size reach the table as CSS custom properties, so a change restyles it without
  touching DOM.

## Toolchain

Build with **`npm run package`**, not bare `pbiviz package` — the script adds `--no-stats`,
which suppresses the `webpack.statistics.prod.html` bundle report otherwise written into the
repo root on every build.

API 1.10 / tools 2.1 → **API 5.11 / tools 7.2.1**. Installed with **npm** (yarn 1 cannot extract
the old tarballs and is not used here).

Runtime dependencies: **`@tanstack/virtual-core`**. `@tanstack/table-core` was installed and
then removed — npm resolves it to v9, whose API is still in flux, and sorting plus substring
filtering over an array is thirty lines worth owning outright. Virtualisation is the part with
real edge cases, so that one stays. Also **`powerbi-visuals-utils-formattingutils`, pinned to
`6.1.2`** — for `valueFormatter` (format-string-aware cell formatting). **Do not bump this past
6.x**: 7.0.0 ships pure ESM (`export {...}`), and tools 7.2.1's locale-trimming webpack loader
(`localizationLoader.js`, wired in `WebPackWrap.js` against any file named
`powerbiGlobalizeLocales.js`) `eval()`s that file expecting CommonJS — packaging fails with
`SyntaxError: Unexpected token 'export'` on 7.0.0. 6.1.2 is the last CJS release and works with
that loader as-is.

- `pbiviz.json` — `apiVersion` 5.11.0. **`externalJS` removed** (gone in tools 3+), `dependencies`
  removed. `supportUrl` is set to the real GitHub issues URL (it started as a placeholder pbiviz
  needed just to package, since replaced).
- `tsconfig.json` — `module: esnext`, `moduleResolution: node`, no `out`, no `.api/*.d.ts`.
  **`strictNullChecks` must stay `false`**: the tool-generated `.tmp/precompile/visualPlugin.ts`
  passes `VisualConstructorOptions | undefined` into the constructor and will not compile otherwise.
  Microsoft's own templates do the same.
- `capabilities.json` — added `privileges: []`, `supportsMultiVisualSelection`, and
  `supportsKeyboardFocus`, plus a `window` data reduction of 30000 rows (there was none, so the
  host applied its own cap). Also a `tooltips` block (`supportedTypes: { default, canvas }`) so
  report authors can assign a custom tooltip page, and **`roles` must be present, even as `[]`**
  — omitting it crashed Power BI Desktop's own authoring UI (`Cannot read properties of undefined
  (reading 'map')` in `desktop.ExploreUIAuthoring.min.js`, right after `AddFieldInRole` /
  `SaveFormattingValues`) — its field-well code unconditionally maps over `tooltips.roles`.
- Deleted `dependencies.json` and the vendored `.api/` folder.

**Format pane note:** `TableSearchSettings` is rebuilt from scratch on every `update()` (the
documented pattern, needed so a pane edit takes effect) — Power BI Desktop appears to key each
card's expanded/collapsed state to that model instance, so a second `update()` a couple of
seconds after load (e.g. a `fetchMoreData` page arriving) can visibly collapse an expanded format
pane back to its default state. Cosmetic, not a bug to chase.

**First-import visual-conversion note:** converting an existing native Table visual into
TableSearch briefly shows the *native* Table's format pane (Style presets, Layout, Grid, Totals,
Sparklines, ...) while the plugin loads, before swapping to TableSearch's own pane. That's Power
BI Desktop's own transition UI, not a TableSearch bug — don't chase it if seen again.

# Next time — start here

**1.3.12.0 is built locally only** (2026-12-26): not pushed, not sent to Partner Center. Tested in
Power BI Desktop 2.161 the same day (update from 1.3.11, totals, filter, sort, tooltip, slicer). 1.3.11.0 is the version Microsoft is validating; keep its package in `dist/`. Change:
numeric columns with no format string in the model get thousands separators and sensible decimals
(`defaultDecimals` in `src/table.ts`); whole-number columns stay as they were, and the filter box matches
with or without the separators.

**Submitted to AppSource 20 Sep 2026**, went to manual validation, and came back **"Attention
needed" on 24 Sep 2026** with three findings:

1. **Filter-in not working** (policy 1180.2.2, blocking) — Microsoft: cross-filtering from other
   visuals (Pie, Donut, Table, Matrix) didn't narrow TableSearch's rows; only Slicer worked. Cause:
   `capabilities.json` had `supportsHighlight: true` (inherited from the LineUp wrapper), so the
   host sent all rows plus a `highlights` array instead of filtered rows, and TableSearch ignores
   highlights. **Fixed**: removed `supportsHighlight` from `capabilities.json`. Packaged as
   **v1.0.0.1**. Not yet retested in Power BI Desktop — do that before resubmitting.
2. **Context menu missing** (policy 1180.2.5, blocking) — **fixed**. `table.ts` now listens for
   `contextmenu` on header cells and body rows and calls back into `visual.ts`, which calls
   `this.selectionManager.showContextMenu(id, { x, y })` after `e.preventDefault()`. Packaged as
   **v1.1.0.0**. Not yet retested in Power BI Desktop.
3. **`sample.pbix` "Unable to connect"** (policy 1180.2.3) — the submitted sample connected to a
   live source. Rebuilding with embedded data: `Sample/` now holds a PBIP project on the Financial
   Sample data with TableSearch placed on the page (it was dropped once already when the data
   source was swapped — check it's still there before exporting). Still needs: export to
   `sample.pbix`, and a "Hints and tips" page (1180.2.3.1, soft fail). Both manual, in Power BI
   Desktop.

What the submission used, for when all three are resolved and it's time to resubmit:

| Field | Value |
| --- | --- |
| Package | `dist/TableSearch.1.3.11.0.pbiviz` (rebuild with `npm run package`; run `npm install` first on a fresh machine) |
| Sample report | `sample.pbix` (Financial Sample data, visual on a page). **Partner Center requires it** — not optional, and it is not in the repo. Built from `Sample/` (PBIP), not yet exported |
| Screenshots | `assets/screenshot-1.png`, `screenshot-2.png` — Partner Center wants exactly 1366×768 PNG, filename alphanumeric/dash/underscore only |
| Support URL | <https://github.com/francesco1119/TableSearch/issues> |
| Privacy policy | <https://github.com/francesco1119/TableSearch/blob/main/PRIVACY.md> |
| Terms of use (EULA) | <https://github.com/francesco1119/TableSearch/blob/main/TERMS.md> |
| Icon | `assets/icon.png`, 300×300 |

Resubmit from the same offer: **Technical configuration** takes the new `.pbiviz` — Partner Center
only reads the version baked into the uploaded package, so editing `pbiviz.json` alone does nothing
there until you rebuild and re-upload. *Notes for certification* are not saved between
submissions, so re-enter them. **Call out Image URL rendering explicitly in the certification
notes** — it fetches an external image per cell, which a reviewer could read as violating "no
network calls", even though the native Table/Matrix visuals do the same thing for that data
category. Packaged as **v1.3.1.0** (also since verified: format strings, totals row, Image/Web
URL rendering, tooltips, keyboard navigation, column resizing — see "The code" above). Not yet
retested end-to-end in Power BI Desktop against a real report for a full pass — do that before
resubmitting.

Optional after that:

- **High Contrast** — the one remaining accessibility item, and a prerequisite for certification.

# Outstanding

Known state and limitations, not a to-do list.

- **Published** at <https://github.com/francesco1119/TableSearch>, branch `main`, MIT, public.
  History starts clean; the inherited clone history survives only on the local `tablesearch` and
  `master` branches, which were never pushed and can be deleted.

- **`pbiviz start` cannot generate a dev certificate on this machine**: `New-SelfSignedCertificate:
  Parameter cannot be processed because the parameter name 'Subject' is ambiguous` — a Windows
  PowerShell 5.1 clash. Packaging is unaffected; only watch mode is blocked.
- **7 optional features** flagged by the packager: Allow Interactions, Color Palette, High
  Contrast, Highlight Data, Landing Page, Localizations, Rendering Events (Context Menu, Tooltips
  and Keyboard Navigation are now implemented and no longer flagged; Highlight Data is flagged
  only because `supportsHighlight` is deliberately absent — see the filter-in fix above). None
  blocks the listing.

- **Not yet built:** High Contrast mode, column-level choice of aggregate for the totals row
  (currently always Sum), and tooltips/context-menu/keyboard-nav polish beyond the default/generic
  behaviour already wired up.

# Where this came from

The user's report is a private Power BI report kept outside this repo. The driving requirement was an *Accelarate* page needing a searchable,
filterable database list that cross-filters the page — which native Power BI slicers cannot do,
because a slicer renders the full domain of its column and is **not** narrowed by another visual's
selection, even with `Edit interactions → Filter` set. A plain table visual is narrowed, which is
the interim fix there.

**Deneb** (Vega/Vega-Lite in Power BI; certified, maintained) was tried and works for a sortable,
cross-filtering table, but **cannot put a filter widget under each column header**: Vega's bound
inputs are an HTML form that vega-embed appends *after* the chart, and placement is not a spec
property. On a tall table they land thousands of pixels below the rows. A working three-search-box
Deneb spec exists alongside that report.

That limitation is the reason TableSearch is worth building.
