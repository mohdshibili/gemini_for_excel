# Host Gemini for Excel on Cloudflare Pages

Pages serves the interface over HTTPS. Pages Functions run the Gemini proxy, using the same request and proposal validation as the local server. Each person enters their own Gemini API key in Settings; the hosted app does not use a shared `GEMINI_API_KEY` secret. **Save connection** remembers the model and, if **Remember key on this device** is checked, the encrypted key in the current Excel or browser profile. Chat requests pass the user's key through the Function to Google.

## Deploy from this folder

Requires Node.js 22.12+ and a Cloudflare account. Run these commands in the project folder (after extracting the local app ZIP, if applicable):

```powershell
npm ci
npx wrangler login
npx wrangler pages project create gemini-excel-add-in --production-branch main
npm run deploy:pages
```

The login command opens Cloudflare for you to authorize. If you have multiple accounts, select the intended account when prompted. Create the project only once; later updates need just `npm run deploy:pages`.

`gemini-excel-add-in` is the default project name in `wrangler.jsonc`. If it is unavailable, choose a unique name, change `name` in that file, and use the same name in the project-create command. The production branch is `main` even when deploying from this folder without Git.

Use the **production** address shown in Cloudflare, such as `https://your-project.pages.dev`, or a custom domain configured for that project. Avoid sharing a one-deployment hash URL. Cloudflare provides the HTTPS certificate; no local server or Office development certificate is needed for the hosted version.

## Install and share

1. Visit your production address and try the browser preview. Open Settings and enter your Gemini key to use real responses.
2. Download **`https://your-project.pages.dev/manifest.xml`**. All URLs in this download automatically point to the domain used to download it, including a configured custom domain.
3. In Excel on the web, open a workbook and choose **Home → Add-ins → More Settings → Upload My Add-in**. Select the downloaded XML. Office menu labels and upload availability vary by account.
4. Choose **Home → Gemini**, enter a key in Settings, select cells, and send a prompt.

**Windows desktop Excel:** use the [hosted Windows installation steps](WINDOWS-HOSTED.md). The **Upload My Add-in** instructions above apply to Excel on the web. Desktop installation uses a trusted shared-folder catalog, including with personal Microsoft accounts.

Send friends that manifest download link. They do not need Node.js or a Cloudflare account. They upload the XML, not the project ZIP. For a ZIP containing the hosted manifest and installation instructions, run on Windows:

```powershell
npm run package:share -- -BaseUrl https://your-project.pages.dev
```

Use the actual production address. This generates `release/Gemini-Excel-Friends-1.0.0.zip`. Desktop installation and organization deployment options are in [START-HERE.md](START-HERE.md).

## Deploy through Git instead

Push the source to your GitHub or GitLab repository and connect it in **Cloudflare → Workers & Pages → Create → Pages**. Use:

| Setting | Value |
| --- | --- |
| Framework preset | None |
| Production branch | `main` |
| Build command | `npm run build:pages` |
| Build output directory | `dist` |
| Root directory | The folder containing `package.json` and `functions/` |
| Node version | Node 22, detected from the root `.node-version` file |

No `NODE_VERSION` environment variable is needed. Remove any existing override if you want Cloudflare to use the version file.

The project name must match `name` in `wrangler.jsonc`. The root `functions/` directory is deployed alongside the built assets. Use Git integration or Wrangler: dashboard drag-and-drop of `dist` does not compile this project's Functions. Choose Git integration at project creation if you want automatic Git deployments; a Direct Upload project cannot later switch to Git integration.

## Configuration and local checks

- Default model: `GEMINI_MODEL` in `wrangler.jsonc`, or override it in the add-in's Settings with a model available to your Google account.
- No database, Node server, or API-key environment variable is required on Cloudflare. The original `.env`/Express setup remains available for local installations.
- `/api/config` always reports `configured: false` because there is no shared key. A saved user model takes precedence over the configured default. Chat requests require `x-gemini-key` and cannot use a host-level secret as fallback.
- Gemini requests and selected cells pass through Cloudflare to Google. The Pages Function does not write chat, workbook data, or keys to storage or logs.
- Pages Function requests use your Cloudflare plan's Workers allowance; Gemini calls use each caller's Google quota/billing. The Express server's in-memory rate limiter is local-server only, not a global Pages rate limit.
- Assets remain embeddable in Excel: `_headers` intentionally has no `X-Frame-Options: DENY/SAMEORIGIN` or restrictive `frame-ancestors` policy.

```powershell
npm test
npm run build:pages
npm run check:pages
npm run smoke:pages
npm run dev:pages
```

The Pages emulator serves `http://localhost:8788`. Test `/api/config`, the browser UI, and `/manifest.xml` there. This HTTP manifest is for emulator checks only; install the HTTPS production manifest in Excel.

## Cloudflare documentation

- [Pages Functions and supported deployment methods](https://developers.cloudflare.com/pages/functions/get-started/)
- [Wrangler configuration for Pages](https://developers.cloudflare.com/pages/functions/wrangler-configuration/)
- [Direct Upload and project creation](https://developers.cloudflare.com/pages/get-started/direct-upload/)
