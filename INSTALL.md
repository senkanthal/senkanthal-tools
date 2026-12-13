# Install Senkanthal Tools in Word

Use the `manifest.xml` from a [published beta](https://github.com/senkanthal/senkanthal-tools/releases).
Word needs internet access to load the add-in and an up-to-date client with
WordApi 1.3 for document operations. The beta uses Microsoft's testing and
sideloading paths. A work or school administrator may restrict those paths.
[Word API requirements](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-requirement-sets) ·
[Organization deployment](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)

## Word on Windows

Use a dedicated network share that you or your IT administrator control. Give
testers read access and put the release's `manifest.xml` in the share.

- To register the dedicated Office catalog using the MSI, close Word and run
  `msiexec /i Senkanthal-Tools-Windows.msi CATALOGUNC="\\server\share"` in
  Command Prompt. Supply the real share path explicitly. Opening the MSI
  without this property stages the manifest under
  `%LOCALAPPDATA%\Senkanthal Tools for Word` for manual setup.
- To configure the catalog manually, enter the UNC path under
  **File → Options → Trust Center → Trust Center Settings →
  Trusted Add-in Catalogs**. Add the catalog and enable **Show in Menu**.

Reopen Word and activate the add-in under **Home → Add-ins → Advanced →
Shared Folder → Senkanthal Tools → Add**. Organization policies still apply.
The MSI does not create a share or copy files onto one.
[Microsoft's Windows instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)

To upgrade, replace the manifest in the dedicated share and run the new MSI,
if installed. To uninstall the MSI, use **Installed apps**. It removes its
per-user files and registry entry. Remove the shared manifest if you own the
share, or ask IT to remove it. If Word still shows a stale ribbon after restart,
use the [Office cache instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/clear-cache).
Clearing the cache affects other add-ins too.

## Word on macOS

If the beta includes **Senkanthal-Tools-macOS.pkg**, quit Word and open the
package. Install it for your user account. Reopen Word, open a document, and
select **Senkanthal Tools** under **Home → Add-ins**.

For manual installation, first open Word once and then quit it. In Finder,
choose **Go → Go to Folder** and enter
`~/Library/Containers/com.microsoft.Word/Data/Documents`. Create a `wef`
folder if needed. Copy `manifest.xml` into it with the name
`senkanthal-tools.xml`. Reopen Word and select the add-in as above.
[Microsoft's Mac instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

To upgrade, quit Word and run the newer package or replace the same
`senkanthal-tools.xml` file. To uninstall, quit Word, remove only that file
from `wef`, and reopen Word. This removes the add-in's only installed file.
If Word still shows the old ribbon, see the cache instructions above.

## Word on the web, including Linux

1. Open a document in Word on the web using a current browser. On Linux, try
   Chrome or Firefox.
2. Go to **Home → Add-ins → More Settings → Upload My Add-in**.
3. Select `manifest.xml`, upload it and open the **Senkanthal** ribbon.

If **Upload My Add-in** is unavailable, ask your administrator whether your
account allows sideloading. To upgrade, remove the previous sideload and upload
the newer manifest. Follow Microsoft's removal instructions for your browser
and account. The browser profile controls where the sideload is available.
[Microsoft's web instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)

## Verify downloads

Compare the asset's SHA-256 digest with the corresponding entry in
`SHA256SUMS`. Run `Get-FileHash .\manifest.xml -Algorithm SHA256` in
PowerShell, `shasum -a 256 -c SHA256SUMS` on macOS, or
`sha256sum -c SHA256SUMS` on Linux. For the last two commands, put the
listed files and `SHA256SUMS` in the same folder.
