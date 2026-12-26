# Verification

Checked on December 26, 2026.

## Functional checks

- **Build:** `npm run build` passed TypeScript checking and production bundling.
- **Tests:** `npm test` covers Excel range limits, rectangular matrices, outside-selection and overlapping proposals, formula/literal separation, stale-data rejection, pinned worksheet IDs, sheet renaming, sample calculations, HTTP validation, secret handling, and mocked Gemini responses and failures. Chart tests cover offset and nonadjacent source ranges, selection confinement, aligned numeric series, pie constraints, source-edit conflicts, sample creation without cell writes, all four native chart types, linked Excel series, stale chart rejection, and ExcelApi 1.7 feature detection. Pages tests cover caller-only keys, ignored shared secrets, model forwarding, abort signals, byte-limited streamed bodies, JSON/method/origin validation, error handling, dynamic manifests for Pages/custom domains, and HEAD responses.
- **Gemini connection:** the Pages chat path sends `hello` with `gemini-3.5-flash-lite` and a synthetic `Sheet1!C4:G14` snapshot, and accepts a mocked JSON-mode answer. The error tests cover both wrapped and unwrapped Google responses without echoing upstream text. A live request with a deliberately invalid key reproduced Google's HTTP 400 `API_KEY_INVALID` response, which the updated handler reports as a key error. No user credentials were used.
- **Worksheet agent:** tests run real QuickJS programs on a blank `BI12:BO23` selection (84 cells, table, format, chart) and on an existing sheet (group, sum, write and chart). They cover bounded execution, scope, known chart data, table overlap preflight, one repair of malformed output or an invalid target, no-cell mode, formula review and cancellation. A separate smoke check ran a compiled Pages Function and its Wasm module in workerd with a mocked Gemini reply. No live Gemini key was used.
- **Blank Sheet1!A1:** tests submit `create a sample data` through the Pages handler with a mock Gemini response. They cover a bad script corrected to a direct cell matrix, destination inference, and two unusable plans followed by the labeled built-in `A1:F9` example. The Office mock receives all eight records; a tailored request or Google quota error does not trigger sample substitution.
- **PivotTables and code drafts:** tests verify the native Office calls, row/column fields, measure aggregation, unsupported hosts, stale sources, and uncertain sync results. The browser check confirms that creating the new sheet requires approval even with Auto-apply on. It also copies each M and VBA draft verbatim in No cells mode with no Apply button. These checks use mock Gemini and Office boundaries.
- **Auto-apply and retries:** the browser/Office mock reproduces the screenshot’s prompt and selection, simulates a failed generation, confirms the draft is restored, resends it, and observes one user message, one native table call and the correct 84-cell write without clicking Apply.
- **Write verification:** tests cover queued edits, rejection of a stale second proposal, recovery after failure, formula-to-value replacements, incorrect read-back, and unexpected changes elsewhere in the shared range.
- **Compare and undo:** Chrome exercised a paged 84-cell comparison, a guarded Undo refused after an intervening edit, restoration of the original blank cells, and the next chat request reporting the edit as undone. Office adapter tests cover mixed formulas and literals, leading zeroes, Boolean and blank cells, formula recalculation, stale receipts, unsupported ranges, and uncertain writes. These checks used a simulated Excel host.
- **Edited workbook copy:** `node scripts/check-chart-ui.mjs` exports a multi-slice `.xlsx` fixture through a mock Office host, adds a literal beginning with `=`, a formula and a linked chart, and checks that no live write occurred. It also rejects a stale export. The resulting file was independently opened with openpyxl: the hidden worksheet, original cell values and styles, original chart, new chart references and cached series values were preserved as expected. Actual desktop Excel export and opening were not exercised here.
- **Whole-sheet and formatting regression:** tests cover offset used ranges independent of selection, empty sheets, the 20,000-cell cap (including Excel's negative overflow sentinel), no silent truncation, selection confinement, new destinations, unseen blank-result formulas, stale whole-sheet proposals, native colors/fonts/alignment/number formatting, preserving values/formulas, and supplying fresh context after a misleading prior assistant reply. Request byte limits are now 2 MB. The Pages handler preserves context scope and formatting actions.
- **Browser workflow:** `node scripts/check-chart-ui.mjs` passed isolated, key-free Chrome checks at 1440px (column, bar, line, pie) and 390px (column). Checks include opening collapsed example prompts, comparing sample revenue by region, previews, creation, exact source references, duplicate-apply prevention, missing-attachment behavior, task-pane overflow, and no uncaught browser exceptions. The plain assistant reply measures **113px** at both widths. The minimal welcome and compact formatting panel were visually reviewed.
- **Theme and task-pane checks:** the same script verifies manual light/dark switching, persistence after reload, Auto mode, live OS preference changes, themed settings, and operation when browser storage is blocked. Mocked Excel checks at **600px, 390px, and 320px** cover dark Office on a light OS, older Office color-based detection, unsupported-host fallback, column-letter headers, no page overflow, and a visible composer. These are browser/Office-mock checks, not a native Excel session. Both themes, narrow panes, settings, charts, and table previews were visually reviewed.
- **Saved connection:** the browser check closes the mock Excel pane and opens a new one in the same profile. It verifies that the first chat uses the restored test key and custom model, and covers cancelled edits, a config outage, clearing the saved key, session-only keys, and blocked storage without overwriting the previous settings. No real keys are used.
- **Context controls and formatting UI:** Chrome checks now exercise Whole sheet with an unrelated single cell selected, Selection with the screenshot's C4:G14 range, and No cells sending `selection: null`. The real React UI and Excel adapter produce and apply mocked header/body/total formats without altering values. Sample-workbook colors are visibly checked. Formatting screenshots at 390px and 320px were visually reviewed; context controls and the composer fit without page overflow.
- **Manifest:** `npm run validate:manifest` passed Microsoft's schema and acceptance validation.
- **Runtime dependencies:** `npm audit --omit=dev` reported **0 vulnerabilities**. Office sideloading development dependencies still have 9 upstream audit findings after updating the direct tooling and running `npm audit fix`.
- **Live preview:** available at `http://localhost:3000` while `npm run dev` runs.
- **UI refresh deployed:** commit `277f41c` passed the Cloudflare Pages deployment check. The public site served the new `index-BTpGmQ-8.js` and `index-D8uVkYRA.css` assets, including the theme preference and dark styles, at `https://gemini-for-excel.pages.dev/?v=277f41c`.
- **Not exercised by these checks:** a live Gemini formatting/chart response or a real Excel host. No local Gemini API key was configured for a live formatting check. Office behavior is covered by adapter mocks, not an Excel integration session. Browser checks intercept the API boundary and do not use the user's API key.

## Cloudflare Pages checks

- `npm run build:pages` passed TypeScript checking and production bundling, including the static manifest template.
- `npm run check:pages` compiled the Pages Functions with Wrangler 4.177.0.
- `npm run smoke:pages` passed against the actual local Workers runtime. It exercised the compiled interface and cached JavaScript, iframe-compatible headers, `/api/config`, dynamic `/manifest.xml`, manifest HEAD, JSON 404s, rejection of requests without a caller key, and the cross-origin guard. It stopped the emulator after checking and made no Gemini API call.
- `npx wrangler whoami` reported that Cloudflare is not authenticated. No Cloudflare project has been created or published by these checks; live deployment requires the owner's login.

## Interface review

The interface uses one DM Sans type family, semantic light/charcoal surfaces, and worksheet-green/mint accents. Browser mode has a working sample table with a compact assistant; Excel mode uses the full task-pane area. The welcome content has a short entrance animation; controls have restrained hover/focus states, with reduced-motion support. The UI refresh adds a compact composer, persistent theme choice, column headers and numeric alignment in proposals, and readable applied states. No stock images or invented endorsements are used. The optional UI/UX skill's search/reference files were unavailable; its inline accessibility and interaction guidance was used instead.

Headless desktop (1440px) and mobile (390px) screenshots were generated and visually reviewed. The mobile review led to larger cell tap targets, and the review also improved muted-text contrast and the visibility of all three starter prompts.

Local screenshots:

- `.taste-skill/desktop.png`
- `.taste-skill/mobile.png`
- `.taste-skill/chart-1440.png`
- `.taste-skill/chart-390.png`
- `.taste-skill/theme-dark-1440.png`
- `.taste-skill/theme-light-1440.png`
- `.taste-skill/theme-settings-390.png`
- `.taste-skill/excel-dark-welcome-320.png`
- `.taste-skill/excel-dark-proposal-390.png`
- `.taste-skill/excel-light-proposal-390.png`
- `.taste-skill/excel-colors-390.png`
- `.taste-skill/excel-colors-320.png`

### Generic design gate

The theme refresh's generic design gate reported **GATE: FAIL 33 (round 2 of 3)** and 19 nonblocking warnings. An unchanged recheck reused the same results. No waivers were added. The gate assumes a full-screen marketing site, while this is a split workbook/chat application with deliberately scrollable panes. These findings remain recorded rather than changing the application into a landing page or hiding it from the checker. The app-specific browser checks above passed.

| Check | Count | Context |
| --- | ---: | --- |
| `hero-fill`, `hero-screen`, `screen-short`, `hero-fold` | 5 | Expects full-viewport marketing heroes rather than a simultaneous workbook and task pane. |
| `flush` | 1 | Compares the workbook note's baseline to the adjacent assistant's top rule. |
| `sample-label` | 1 | Requests removal of sample labels; those labels truthfully distinguish local sample responses and data from Gemini and the user's workbook. |
| `overlap-text` | 2 | Reports rows and starter text clipped at internal scroll boundaries; the fixed composer and table footer remain outside those scroll containers. |
| `no-visual` | 1 | Does not recognize the working spreadsheet table as a product visual. |
| `cta` | 2 | Looks for marketing calls to action; the application has prompt, send, selection, and workbook controls. |
| `copy-headline`, `heading-scale` | 2 | Compares headings in two independent application panels to a marketing hero heading. |
| `field-label` | 2 | Range box and chat composer have explicit screen-reader labels and contextual UI, rather than separate visible form-field headings. |
| `moment-none` | 1 | Expects a decorative marketing animation section in the spreadsheet tool. |
| `section-height`, `one-section`, `one-heading` | 5 | Expects every section, including the footer, to occupy a full screen and prohibits side-by-side panel headings. |
| `container-edges` | 6 | Expects marketing-site wrappers and a single content column rather than React's root and the working split view. |
| `menu-toggle` | 1 | Misidentifies the sun/moon action as a navigation menu; its accessible label names the theme it switches to. |
| `edge-left` | 3 | Flags intentional icon/text indentation and inset task-pane content. |
| `bleed-one-side` | 1 | Flags the intentionally horizontally scrollable spreadsheet on mobile. |

Warnings include marketing fold/call-to-action counts, centered helper text, section spacing, and navigation-family expectations. The existing worksheet-green brand and DM Sans typography were retained, with charcoal/mint dark tokens; no new marketing palette, hero, shader, scene, or decorative animation was added. Copy stays focused on worksheet actions. No assumed business facts, stock photographs, or client-asset placeholders were introduced. This is not a claim of full accessibility certification or comprehensive end-to-end coverage.
