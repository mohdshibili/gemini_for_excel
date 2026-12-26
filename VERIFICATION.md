# Verification

Checked on December 26, 2026.

## Functional checks

- **Build:** `npm run build` passed TypeScript checking and production bundling.
- **Tests:** `npm test` passed **51 tests across 6 files**. Coverage includes Excel range limits, rectangular matrices, outside-selection and overlapping proposals, formula/literal separation, stale-data rejection, pinned worksheet IDs, sheet renaming, sample calculations, HTTP validation, secret handling, and mocked Gemini responses and failures. Chart tests cover offset and nonadjacent source ranges, selection confinement, aligned numeric series, pie constraints, source-edit conflicts, sample creation without cell writes, all four native chart types, linked Excel series, stale chart rejection, and ExcelApi 1.7 feature detection. Pages tests cover caller-only keys, ignored shared secrets, model forwarding, abort signals, byte-limited streamed bodies, JSON/method/origin validation, error handling, dynamic manifests for Pages/custom domains, and HEAD responses.
- **Browser workflow:** `node scripts/check-chart-ui.mjs` passed isolated, key-free Chrome checks at 1440px (column, bar, line, pie) and 390px (column). Checks include previews, creation, exact source references, duplicate-apply prevention, missing-attachment behavior, task-pane overflow, and no uncaught browser exceptions. The plain assistant reply measures **133px** at both widths, instead of inheriting the sidebar's 710px minimum height. Chart screenshots were visually reviewed.
- **Manifest:** `npm run validate:manifest` passed Microsoft's schema and acceptance validation.
- **Runtime dependencies:** `npm audit --omit=dev` reported **0 vulnerabilities**. Office sideloading development dependencies still have 9 upstream audit findings after updating the direct tooling and running `npm audit fix`.
- **Live preview:** available at `http://localhost:3000` while `npm run dev` runs.
- **Not exercised by these checks:** a real Gemini chart request or a real Excel host. Office behavior is covered by adapter mocks, not an Excel integration session. Browser checks force local sample mode and do not use the user's API key.

## Cloudflare Pages checks

- `npm run build:pages` passed TypeScript checking and production bundling, including the static manifest template.
- `npm run check:pages` compiled the Pages Functions with Wrangler 4.177.0.
- `npm run smoke:pages` passed against the actual local Workers runtime. It exercised the compiled interface and cached JavaScript, iframe-compatible headers, `/api/config`, dynamic `/manifest.xml`, manifest HEAD, JSON 404s, rejection of requests without a caller key, and the cross-origin guard. It stopped the emulator after checking and made no Gemini API call.
- `npx wrangler whoami` reported that Cloudflare is not authenticated. No Cloudflare project has been created or published by these checks; live deployment requires the owner's login.

## Interface review

The interface uses one DM Sans type family, neutral surfaces, and worksheet-green accents. Browser mode has a working sample table with a compact assistant; Excel mode uses the full task-pane area. The welcome content has a short entrance animation; controls have restrained hover/focus states, with reduced-motion support. No stock images or invented endorsements are used.

Headless desktop (1440px) and mobile (390px) screenshots were generated and visually reviewed. The mobile review led to larger cell tap targets, and the review also improved muted-text contrast and the visibility of all three starter prompts.

Local screenshots:

- `.taste-skill/desktop.png`
- `.taste-skill/mobile.png`
- `.taste-skill/chart-1440.png`
- `.taste-skill/chart-390.png`

The original marketing-page layout checker finished **OPEN with 11 findings**, rather than PASS. No waivers were added. This checker was not rerun for the chart update; targeted browser workflow and screenshot checks were used instead. The original findings are documented here because its landing-page assumptions do not match a scrollable spreadsheet application:

| Check | Count | Context |
| --- | ---: | --- |
| `hero-fill` | 1 | Interprets the reordered mobile assistant and workbook as consecutive marketing hero sections. |
| `overlap-text` | 1 | Reports table rows under the scroll viewport's bottom edge; the table is clipped inside its scroll container. |
| `no-visual` | 1 | Does not recognize the working spreadsheet table as a product visual. |
| `cta` | 2 | Looks for marketing calls to action; the application has prompt, send, selection, and workbook controls. |
| `edge-left` | 3 | Flags intentional icon/text indentation and inset task-pane content. |
| `screen-short` | 1 | Expects the workbook panel to be an entire viewport high. |
| `hero-fold` | 1 | Expects a full-viewport marketing hero below a navigation bar. |
| `bleed-one-side` | 1 | Flags the intentionally horizontally scrollable spreadsheet on mobile. |

The checker also reported 10 nonblocking warnings, including small inline controls, and could not complete its 1440px consistency walk. Desktop screenshots were generated successfully using the separate screenshot tool. This is not a claim of full accessibility certification or comprehensive end-to-end coverage.
