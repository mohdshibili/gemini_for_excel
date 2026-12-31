# Gemini for Excel

A Gemini agent for Excel. Give it a goal such as “Calculate revenue for each row, then chart the results.” The agent can write the formulas, read back Excel’s calculated values, then build a chart from those values. Review each step by default or open the **Whole sheet** menu in the prompt box and turn on **Auto-apply edits** for the current pane session.

The browser preview includes an interactive sample workbook and clearly labeled local sample responses. Connecting a Gemini key enables real responses in either the browser preview or Excel.

## Appearance

Use the **sun / moon button** at the top of the assistant to switch between light and dark. **Settings → Appearance** also offers **Auto**, which follows Excel's theme when supported and otherwise your system. The theme choice is saved on this device. Chat, change previews, charts, and settings all follow the selected theme.

Gemini highlights formula results with **dark green text** and preserves each cell’s background. To color existing formulas or update an older filled highlight, open the scope menu in the prompt box, choose **Whole sheet** (used cells) or **Selection**, then **Highlight formulas** in the same menu. No API key is needed. On ExcelApi 1.6+ the saved conditional formatting rule follows recalculation; replacing a formula with a fixed value reveals the original font color. Literal text such as `=A1` keeps its formatting. Edited `.xlsx` copies use the same text-only rule for formula writes.

## Start locally

Requires **Node.js 22.12+** and npm.

```powershell
npm install
Copy-Item .env.example .env
npm run dev
```

Open **http://localhost:3000** for examples and installation instructions, or go straight to the [sample workbook](http://localhost:3000/demo). To enable Gemini in the workbook, either:

- Open **Settings**, paste a key from [Google AI Studio](https://aistudio.google.com/apikey), choose your model, and select **Save connection**. Reopening the pane in the same profile restores both. Uncheck **Remember key on this device** before saving for a session-only key; the model is still remembered. To remove the saved key, choose **Clear key → Save connection**.
- Set `GEMINI_API_KEY` in `.env`, then restart the server. The key remains server-side and is never bundled into the frontend.

The default model is `gemini-helium`. Override `GEMINI_MODEL` in `.env` or enter an available text model ID in Settings. API availability and billing depend on your Google project. Requests use the Gemini Interactions API in JSON mode with `store: false`; the add-in validates answers and worksheet actions. Chat distinguishes rejected keys, unavailable models, project access restrictions, and quota errors when Google identifies the cause.

## Load in Excel

1. Install and trust the Office development certificate:
   ```powershell
   npm run certs
   ```
2. Set `HTTPS=true` in `.env` and restart `npm run dev`.
3. Visit **https://localhost:3000** once and verify that the certificate is trusted.
4. With desktop Excel installed on Windows, keep the server running and run:
   ```powershell
   npm run sideload
   ```
   Alternatively, in Excel on the web use **Home → Add-ins → More Add-ins → My Add-ins → Upload My Add-in**, then choose `manifest.xml`. Menu labels and availability can vary with your Microsoft 365 tenant. See [Microsoft's sideloading instructions](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing) for Windows, Mac, and web alternatives.
5. Choose **Gemini** on Excel's **Home** ribbon. Add your API key if it isn't configured on the server.
6. Ask a question in the prompt box. Its **Whole sheet** menu also offers **Selection** and **No cells**. Expand **Example prompts** for ideas. Review any proposal before choosing **Apply changes** or **Create chart**.

### Try an edit on a workbook copy

In desktop Excel, leave **Auto-apply edits** off, open an `.xlsx` workbook, and ask, for example, “Create a column chart of revenue by month.” Choose **Open edited copy** below the preview. The add-in exports the current workbook, edits its file contents locally, and opens the result as a separate workbook. Use **Save As** there to keep it. The original stays open; the workbook file is never uploaded to Gemini. Chat still shares the context selected in the composer.

This option supports values, local arithmetic/aggregate formulas, and linked column, bar, line, or pie charts in standard `.xlsx` files up to 12 MB (64 MB unpacked). It requires the host's **CompressedFile** export and **ExcelApi 1.8** open-workbook API. Use the regular Apply button for formats, tables, PivotTables, formulas outside the local subset, or Excel on the web. Protected sheets, signed files, macros, and edits inside merged cells or existing tables are not supported by the file editor.

Use `npm run unsideload` to remove the development registration. `manifest.xml` points to HTTPS port **3000**; if you change the host or port, update every manifest URL.

## Package and share

Run **`npm run package:share`** on Windows to create `release/Gemini-Excel-Addin-1.0.0-local.zip`. It includes the built app, source, manifest, and three setup/start/sideload shortcuts. API keys, local `.env` files, certificates, and `node_modules` are excluded. Friends extract the ZIP and follow **START-HERE.md**. Each local installation needs Node.js and its local HTTPS server running.

For friends to install without running a server themselves, host the app at a public HTTPS origin, then run:

```powershell
npm run package:share -- -BaseUrl https://your-real-app.example
```

This additionally creates `release/Gemini-Excel-Friends-1.0.0.zip` with an XML manifest pointing to that host. Friends upload the **extracted XML** in Excel on the web. The command does not deploy the app. A directly uploaded Microsoft 365 **unified ZIP package** is a different format and requires compatible Office clients and work/school accounts. See [the installation and sharing guide](distribution/START-HERE.md) for details and desktop options.

## Host on Cloudflare Pages

The interface and Gemini proxy are ready for Pages + Pages Functions. Each user supplies their own Gemini key in Settings.

```powershell
npx wrangler login
npx wrangler pages project create gemini-excel-add-in --production-branch main
npm run deploy:pages
```

Once deployed, download **`https://YOUR-PROJECT.pages.dev/manifest.xml`** and upload it in Excel. The downloaded manifest automatically uses your hosted domain. Friends need neither Node.js nor a local server. See [the Cloudflare guide](distribution/CLOUDFLARE.md) for project naming, Git deployment, custom domains, and sharing.

### Example prompts

- In the browser sample, choose **Example prompts → Calculate revenue for each row, then chart the results** to try a two-step task without an API key. Choose **Apply and continue** to write the formulas, then **Create chart** after reviewing the calculated data.
- “Make a table of fictional sales orders” writes headers and records into ordinary cells. For a native table with filter buttons, ask “Create an Excel Table of fictional sales orders” or “Convert this range into an Excel Table.”
- With **Whole sheet** selected: “Total revenue by region, write the summary below the data, and chart it.”
- On an empty sheet: “Create sample data.” Small datasets can be returned as rows directly. If Gemini twice fails to provide a usable plan for a plain sample-data request in a new conversation, the add-in offers its labeled, built-in fictional sales data.
- “Create a PivotTable showing total Revenue by Region.” Review the source, fields, and destination, then choose **Create PivotTable**. The report opens on a new worksheet.
- “Write a Power Query M query that groups the Orders table by Region and sums Revenue” or “Write a VBA macro to autofit the selected columns.” Use **Copy code** and review the draft in Excel’s editor.
- “Explain the formulas in this selection.”
- “Summarize these sales figures and identify unusual rows.”
- “Compare revenue by region.” The agent can calculate grouped totals from the shared cells and cite the source ranges. This example also works without a key in the browser sample.
- “Fill F2:F9 with revenue formulas using the units in D and unit price in E.” Use **Whole sheet**, or select **A1:F9** in **Selection** mode.
- “Trim leading and trailing spaces from these names, preserving formulas.”
- “Create a column chart of revenue using month labels.” Use **Whole sheet** or include the data in **Selection**, then choose **Create chart** below the preview. Each source row is plotted separately.
- “Add colors.” Review the proposed header/body/total styling, then choose **Apply changes**.

## Behavior and limits

- **Whole sheet** (default) reads the active sheet’s entire used range, including values, formulas, and sheet/address metadata. No highlighted range is needed. Formatting-only empty cells outside that range are not included. Supports up to **20,000 cells** in the used rectangle; larger sheets show a clear limit instead of silently truncating data. Empty sheets are represented by blank A1.
- **Selection** reads only the selected rectangle (up to **2,000 cells**). **No cells** allows general Excel questions without sharing cell data. Other worksheets are not included in any mode.
- Reads fresh context immediately before each request, then sends it with the prompt and up to 12 recent chat messages to Google. Prior cell snapshots are not resent; prior replies may still contain data. Requests have a **2 MB** limit. Conversations are not saved. Remembered API keys are encrypted using Web Crypto; the ciphertext and non-exportable key are kept in the add-in’s IndexedDB, outside the workbook. Excel and a standalone browser may have separate storage. If storage is blocked, Settings reports that changes are session-only.
- Gemini can write a short worksheet program per request instead of emitting every cell or requiring a handler for each task. The server runs it on the shared snapshot in an isolated QuickJS WebAssembly runtime with memory and instruction limits. It can filter, group, sort, generate rows or calculate a read-only answer using JavaScript. Only validated worksheet operations reach Office.js; the program has no Office, network, filesystem, or API-key access.
- A generated grid can mix numbers, booleans, literal text, fixed dates and live formulas. Fixed dates are written as numeric Excel dates using the workbook’s 1900 or 1904 date system and shown as `yyyy-mm-dd`. Expand **Proposed changes** to review the individual cells before applying an edit.
- Gemini can request up to two read-only calculator rounds and correct a rejected plan or tool call once. If correction fails, it can give manual Excel steps or ask a clarifying question in a final reply that cannot edit the workbook. This allows at most five model calls within one 60-second deadline. A failed plan writes nothing. Failed generation restores the draft without duplicating the user’s message on retry.
- **Auto-apply edits** is off by default and resets on reopening the pane. When on, validated edits can overwrite cells and the task pane records the applied operations and ranges. Arithmetic and simple aggregates using local cells can be applied automatically; other formula plans stay in review. No cells mode cannot write. A partially confirmed Excel write is never automatically replayed.
- A task can span **up to four steps**. When later work needs a write’s result, the proposal shows **Next**. **Apply and continue** applies the current step and sends Gemini the same goal, a receipt of applied operations, and fresh data from the original worksheet or selection. Excel should be in Automatic calculation mode for follow-ups after cell writes. The final proposal needs no extra model call. **Stop task** cancels pending work; a write already in progress can finish. Applied edits stay visible in chat if a later step fails or is stopped. Each step uses the same review and range limits; **Open edited copy** is available only for eligible final proposals.
- Validates model output on the server and again before applying. Proposals stay pinned to the original worksheet ID even if the active sheet or selection moves. Selection-mode edits stay inside that range. Whole-sheet proposals may add data to empty destinations elsewhere on the same sheet; these destinations are checked before writing.
- Checks the original cell values and formulas before writing; stale proposals are rejected. Excel coauthoring changes can still occur between the check and write because Office.js does not offer transactional compare-and-swap.
- **Compare cell changes** shows the original and proposed contents side by side before you apply. Page through every changed address; unchanged cells are counted separately. After applying, the pane checks the written cells and inputs outside the write in the shared range. An unconfirmed write cannot be replayed. Replacing an existing formula with a fixed value requires review even with Auto-apply enabled.
- **Undo cell edit** restores the most recent eligible live edit in the current conversation, including Auto-applied edits. It checks every target on the original worksheet before writing, leaves unrelated edits alone, and verifies the restored contents. It works in the sample and on ExcelApi 1.13+ for regular cells; mixed plans, tables, merged cells, array/spill ranges and rich data types are excluded. It restores cell contents, not formatting or objects. Undo history is kept in memory and cleared on a new conversation or pane reload.
- Applies one proposal at a time per connected workbook. Panes from the same origin also share a lock where Excel supplies a document URL and the host browser supports Web Locks. This does not lock out other users or native Excel edits.
- Supports plain values, formulas, **native Excel tables**, **cell formatting**, and **column, bar, line, and pie charts**. Tables use a unique text header per column and cannot overlap existing tables. Formatting includes fill/text colors, bold, italic, font size, number formats, alignment, wrapping, and column autofit. Up to 8 operations per response; 2,000 cells per write, table or chart, and 20,000 per format. Formats may overlap and are applied in order.
- Chart previews include the exact source data; choose **Create chart** to insert a native chart on the source worksheet without replacing cells. Excel charts remain linked to their source ranges. Creating charts requires **ExcelApi 1.7**; whole-sheet context requires **1.4**.
- Charts support up to 200 category rows and 6 numeric series. They can use attached cells or known values written earlier in the same plan, including a summary computed from the original rows. Excel must calculate newly written formulas before those results can be charted. Pie charts require one nonnegative series with a positive value.
- **Native PivotTables** require ExcelApi **1.8**. Choose row and optional column fields and up to six measures (sum, count, average, min or max), using distinct headers. The source can span the whole shared range, up to 20,000 cells in Whole sheet mode. Each report opens at A1 on a new worksheet, so it cannot overwrite existing content. Creating the worksheet requires a review click even with Auto-apply on. The browser sample previews the layout only.
- **Power Query and VBA** are manual code drafts. The pane provides M for Power Query’s Advanced Editor and VBA for desktop Excel’s Visual Basic editor. Office.js does not expose query authoring or VBA module installation/execution. Drafts never run on Apply and cannot be combined with workbook edits in one proposal. No other worksheet contents or external data connections are automatically read.
- Formula changes are explicit; formula-looking text in value changes is escaped. Review generated formulas before applying. Edits can replace existing cell contents. Excel can reject protected, merged, or incompatible cells; check the workbook after a write error because Office.js does not guarantee rollback.
- Browser sample data, formatting, and created charts reset on reload. The grid starts at A1:F20 and expands as needed up to T100, including when a connected Gemini request adds a wider table. Sample charts capture the values at creation time. The demo evaluates the sample revenue formulas only; other formulas are displayed as text. The browser shows colors, fonts, and alignment; Excel applies actual formulas, number formats, wrapping, and autofit.
- `New conversation` clears chat but does not revert workbook edits.

## Commands

| Command | Purpose |
| --- | --- |
| `npm run dev` | Express API + Vite development UI on one origin |
| `npm run build` | Type-check and build the frontend |
| `npm start` | Serve the built frontend and Gemini API proxy |
| `npm test` | Range, proposal, stale-write, proxy, and mocked Gemini tests |
| `node scripts/check-chart-ui.mjs` | Headless context, formatting, theme, chart, and task-pane checks (requires the dev server and Chrome/Edge; optional `CHROME_PATH`) |
| `npm run validate:manifest` | Validate the Office XML manifest |
| `npm run certs` | Install/trust the localhost HTTPS certificate |
| `npm run sideload` | Sideload into desktop Excel on Windows |
| `npm run package:share` | Build a shareable local ZIP (Windows); optional `-- -BaseUrl https://host` also produces the hosted XML friend package |
| `npm run build:pages` | Build the UI and include the manifest template for Cloudflare Pages |
| `npm run check:pages` | Compile Pages Functions locally without deploying |
| `npm run smoke:pages` | Check the built app in the Workers runtime, then close the emulator |
| `npm run dev:pages` | Build and run the Pages emulator on port 8788 |
| `npm run deploy:pages` | Build and publish to Cloudflare Pages (requires login and a project) |

## Project layout

```text
src/App.tsx            Sidebar chat, settings, proposal review, sample workbook UI
src/ChartPreview.tsx   Lazy-loaded chart previews and accessible source-data tables
src/theme.ts          Persisted appearance choice, Office/system detection, and theme hook
src/workbook.ts        Office.js and browser workbook adapters
src/demo.ts            Explicit local sample responses
shared/contracts.ts   Request/response validation, range bounds, literal escaping
shared/range-stats.ts  Read-only calculations and group comparisons on shared cells
server/gemini.ts       Gemini agent loop and stateless Interactions API calls
server/worksheet-program.ts  Isolated per-request computations and reusable worksheet operations
server/app.ts          Same-origin API, validation, rate limits, error handling
server/index.ts        HTTP/HTTPS server and frontend hosting
server/pages.ts        Web-standard API handler for Cloudflare, using caller-supplied keys
functions/            Pages API routes and hosted manifest download
wrangler.jsonc        Cloudflare Pages configuration
manifest.xml          Excel ribbon command and task-pane registration
tests/                Behavioral and mocked API tests
```

## Deployment

For Cloudflare, use the Pages commands above; the native Functions handler reuses the Gemini integration and validation without running Express. Hosted chat requires each caller's own key and ignores server-wide Gemini secrets.

For conventional Node hosting, the server binds to `127.0.0.1` by default. Run behind an HTTPS reverse proxy that preserves the public Host header, and set `HOST` appropriately. The landing page’s manifest download uses that HTTPS origin. Leave `GEMINI_API_KEY` unset for public bring-your-own-key hosting. A shared owner-paid key requires authentication and per-user quota controls. Never use a `VITE_` environment variable for an API key.

The add-in has automated tests and a browser demo; real Gemini calls require your key, and final Office host verification requires Excel. This project is independent of Google and Microsoft.
