# Install Senkanthal Office in Word

These commands use current-user Office developer sideloading. They do not
require Bun, Node.js, npm, Git, Python, administrator privileges, Homebrew or
sudo. This is a Microsoft testing/sideloading mechanism, not Microsoft's
official public production distribution channel; organization policy may
disable it.

## Quick commands

Windows PowerShell 5.1 or 7+:

```powershell
irm https://dist.senkanthal.org/office/install.ps1 | iex
irm https://dist.senkanthal.org/office/update.ps1 | iex
irm https://dist.senkanthal.org/office/uninstall.ps1 | iex
```

macOS Intel and Apple Silicon:

```bash
curl -fsSL https://dist.senkanthal.org/office/install.sh | bash
curl -fsSL https://dist.senkanthal.org/office/update.sh | bash
curl -fsSL https://dist.senkanthal.org/office/uninstall.sh | bash
```

For inspection before execution, download the script first with
`Invoke-WebRequest` or `curl -fsSLO`, inspect it, then run it locally.

Select a channel or immutable version with `SENKANTHAL_OFFICE_CHANNEL` and
`SENKANTHAL_OFFICE_VERSION`, or `-Channel` and `-Version` on PowerShell. The
When run interactively, the script scans the available channels and shows their
latest versions. Press Enter to select stable/latest; `beta` and `prerelease`
are available when published. An unavailable stable channel fails instead of
silently selecting beta.

The installer validates HTTPS downloads, release metadata, SHA-256, safe XML
parsing, the permanent production GUID and resource origins. Checksums protect
against corruption in transit but do not authenticate a compromised
distribution origin. Future releases may add signing and Authenticode.

Word needs internet access to load the add-in and an up-to-date client with
WordApi 1.3 for document operations. A work or school administrator may
restrict sideloading.
[Word API requirements](https://learn.microsoft.com/en-us/javascript/api/requirement-sets/word/word-api-requirement-sets) ·
[Organization deployment](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)

## Word on Windows

The installer stores the validated production manifest at
`%LOCALAPPDATA%\Senkanthal\Office\manifest.xml` and registers only the
production GUID under the current user's Office developer key. It preserves
the development GUID and unrelated registry values, including `RuntimeLogging`.
Close Word before installing, updating or uninstalling. The scripts never
terminate Word and never require administrator privileges.

[Microsoft's Windows sideloading instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/create-a-network-shared-folder-catalog-for-task-pane-and-content-add-ins)

## Word on macOS

The installer places `senkanthal-office.xml` in
`~/Library/Containers/com.microsoft.Word/Data/Documents/wef/`. Quit Word
before installing, updating or uninstalling. Reopen Word and select the
add-in under **Home → Add-ins**. The scripts preserve unrelated manifests and
support both Intel and Apple Silicon. The documented sideloading mechanism is
[Microsoft's Mac flow](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac).
[Microsoft's Mac instructions](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

Restart Word after an update. Uninstall removes only the Senkanthal manifest;
do not clear the Office cache automatically because it can affect other add-ins.

## Word on the web, including Linux

Microsoft Word desktop is not natively available on Linux. On Linux, use Word
on the web in a current Chrome or Firefox browser where your account permits
sideloading:

1. Open a document in Word on the web.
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
