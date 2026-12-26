# Gemini for Excel — install and share

## What is in this ZIP?

This is the **local app bundle**: the built interface, Gemini server, source code, Excel XML manifest, and Windows setup shortcuts. Extract the ZIP before using it. Excel does **not** install this app bundle directly.

The bundle contains no API key. Each person can enter their own Gemini API key in the add-in's Settings.

## Install on your Windows computer

You need desktop Excel, an internet connection, and **Node.js 22.12 or newer** from https://nodejs.org/ (the current LTS is suitable).

1. Extract the whole ZIP to a folder you can keep, such as `Documents\Gemini for Excel`.
2. Double-click **1-Setup-Windows.cmd** once. It downloads dependencies and asks Windows to trust the localhost development certificate.
3. Double-click **2-Start-Windows.cmd**. Leave its window open while using the add-in.
4. Double-click **3-Add-to-Excel-Windows.cmd**. This uses Microsoft's development sideloading tool to register and open the add-in in desktop Excel.
5. In Excel, choose **Home → Gemini**. Open **Settings**, enter your Gemini API key, and save.
6. Leave **Whole sheet** selected to ask about the active sheet without highlighting cells. Choose **Selection** for a specific range, or **No cells** for general questions. Try “add colors,” review the preview, then choose **Apply changes**.

After the first setup, run **2-Start-Windows.cmd** whenever you want to use the add-in. This local version needs the server running on your computer. If the port is in use, close the other instance first. Keep the folder in place after installation.

### Excel on the web

With the local HTTPS server running, visit https://localhost:3000 to check that its certificate is trusted. Open a workbook at https://office.com/, then choose **Home → Add-ins → More Settings → Upload My Add-in** and select the extracted **manifest.xml**. Some Office versions call the dialog **Advanced** or **More Add-ins**. Account policies can hide the upload option.

### Mac

Use the commands in `README.md`: `npm ci`, `npm run certs`, then start the app with `HTTPS=true npm start`. Follow Microsoft's [Mac sideloading instructions](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac). The `.cmd` shortcuts are for Windows.

### Remove the local add-in

From a terminal in this folder, run `npm run unsideload`. Close the server window when you finish using the app.

## Share with friends without a local server

To install the already-hosted app in **Windows desktop Excel**, follow [WINDOWS-HOSTED.md](WINDOWS-HOSTED.md). Use the hosted manifest and a trusted shared-folder catalog; the local setup scripts above are not needed for that installation.

For the easiest friend experience, the owner hosts the app once on a **public HTTPS URL**. Friends then install a tiny manifest; they do not need Node.js or these setup scripts.

**Cloudflare Pages:** follow [CLOUDFLARE.md](CLOUDFLARE.md). This project includes Pages Functions and an automatic hosted `/manifest.xml` download. The steps below are for conventional Node.js hosting.

1. Deploy this Node.js app to a hosting service that runs a web server. Build with `npm ci && npm run build`; start with `npm start`.
2. Set `HOST=0.0.0.0` and use the host's `PORT`. When the hosting service provides HTTPS at its edge, keep the app's `HTTPS=false`.
3. Leave `GEMINI_API_KEY` unset for a bring-your-own-key setup. Each friend enters a key in Settings. This app's hosted server handles their chosen sheet context and API request.
4. From the project on Windows, run:

   ```powershell
   npm run package:share -- -BaseUrl https://your-real-app.example
   ```

5. Send the generated **Gemini-Excel-Friends-…zip**. Friends extract it and upload its `manifest.xml` in Excel on the web, using the instructions inside. Every manifest URL points to your hosted service, not their localhost.

The package command checks that the address is HTTPS and replaces all local manifest URLs. It does not deploy the website or verify that the chosen host is online. The hosted app must remain available.

## Can friends upload one ZIP directly?

There are two distinct formats:

- **Office XML manifest (this add-in today):** users upload `manifest.xml`. The ZIP is only a way to send the files. This is the more compatible choice for personal Microsoft accounts and older Office clients.
- **Microsoft 365 unified app package:** a small ZIP containing `manifest.json` and icons can be installed through supported Microsoft 365 upload/deployment flows. This needs compatible Office clients and a **work or school account**; personal Microsoft accounts do not support this format. The package still points to the hosted web app; it does not embed and run the server.

A unified package can be generated after the hosting URL and account requirements are known. No unified package is included in this local bundle.

Sideloading is Microsoft's testing route, suitable for trying the app with friends. For general distribution, publish through **Microsoft Marketplace**; for a work/school organization, an administrator can deploy it through **Microsoft 365 Admin Center → Integrated apps**.

## Microsoft documentation

- [Upload an XML manifest in Office on the web](https://learn.microsoft.com/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
- [Windows shared-folder testing](https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)
- [Unified manifest account and platform support](https://learn.microsoft.com/office/dev/add-ins/develop/unified-manifest-overview#client-and-platform-support)
- [Deployment and publishing](https://learn.microsoft.com/office/dev/add-ins/publish/publish)
