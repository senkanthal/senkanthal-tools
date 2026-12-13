# Office

## Sideload

Start the local HTTPS server using the [README](../README.md).

- **Windows** uses `bun run word:start` and `bun run word:stop`. [Debugging guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/debug-add-ins-overview)
- **Word on the web** uses **Home → Add-ins → More Settings → Upload My Add-in**. Upload `apps/office-addin/manifest.xml` from an account that allows sideloading. [Web sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
- **macOS** uses the Word add-in folder or the Microsoft debugging CLI. Trust the localhost certificate before opening the pane. [Mac sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

## Host checks

Use a disposable document. Confirm both ribbon commands, theme switching, and keyboard use in a narrow pane. Convert `jkpo;` to `தமிழ்` in single and equally formatted split runs, then check nearby text, formatting, and Undo. Test a confirmed plain-body write, and verify that protected or unsupported content and a moved selection block a write. Compose and insert `enna seikiraai`, then try loading Roman text from a selection.

Windows desktop has been exercised in Word. macOS, Word on the web, and mobile still need host verification. See [verification](VERIFICATION.md) for the checks completed.

## Release

Build with `bun --bun run build`, then generate the manifest with the final HTTPS URL.

```sh
bun --bun run manifest:production https://tools.example.org/office
bunx --no-install office-addin-manifest validate dist/manifest.xml
```

Serve `apps/office-addin/dist` at that URL and allow Word on the web to frame the pane. Revalidate HTML and the manifest on updates. Cache fingerprinted assets by URL.

Public release still needs verification against the hosted manifest in each supported Word client, published privacy and support pages, and corresponding source. Sideloading is for development. Use your Microsoft 365 admin portal for an organization or Microsoft Marketplace for public distribution. [Microsoft deployment guide](https://learn.microsoft.com/en-us/office/dev/add-ins/publish/publish)
