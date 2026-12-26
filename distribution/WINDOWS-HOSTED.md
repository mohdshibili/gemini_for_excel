# Install the hosted add-in in Windows desktop Excel

For Windows desktop Excel, including a personal Microsoft account, use Microsoft's shared-folder sideloading method. The app runs on Cloudflare; Node.js and a local web server are not required.

1. Create a folder you can keep, such as `Documents\Gemini-Excel-Catalog`.
2. Download [manifest.xml](https://gemini-for-excel.pages.dev/manifest.xml) into that folder. If you received the friend ZIP, extract its `manifest.xml` into the folder instead.
3. Right-click the folder in File Explorer, choose **Properties → Sharing → Share**, and share it with your own Windows user account with **Read/Write** access. Copy the **Network Path** Windows displays, for example `\\YOUR-PC\Gemini-Excel-Catalog`.
4. In Excel, open **File → Options → Trust Center → Trust Center Settings → Trusted Add-in Catalogs**.
5. Paste that network path into **Catalog Url**, select **Add catalog**, check **Show in Menu**, and select **OK** to close both settings dialogs.
6. Close all Excel windows and reopen Excel.
7. Choose **Home → Add-ins → Advanced → Shared Folder**, select **Gemini for Excel**, and choose **Add**. Some Excel versions expose this dialog through **Insert → My Add-ins → Shared Folder**.
8. Choose **Home → Gemini**, open **Settings**, and enter your Gemini API key.

Keep the catalog folder and its manifest in place. In the catalog settings, use the full `\\computer\share` network path shown by Windows, not the `C:\...` folder path or the Cloudflare website address.

If **Shared Folder** is missing, confirm **Show in Menu** is checked and restart Excel. If the list is empty, open the copied network path in File Explorer, confirm `manifest.xml` is there, and select **Refresh** in the add-ins dialog if available.

This is Microsoft's sideloading route for testing with friends. For general distribution, publish through Microsoft Marketplace.

[Microsoft's Windows shared-folder instructions](https://learn.microsoft.com/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)
