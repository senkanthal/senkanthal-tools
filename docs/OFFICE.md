# Office development and beta release

## Development

Start the local HTTPS server using the [README](../README.md).

- **Windows** uses `bun run word:start` and `bun run word:stop`.
  [Debugging guide](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/debug-add-ins-overview)
- **Word on the web** can upload the development XML when the browser can reach
  the HTTPS server and the account permits sideloading.
  [Web sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-office-add-ins-for-testing)
- **macOS** uses the Word add-in folder or Microsoft's debugging CLI. Trust the
  development certificate before opening the pane.
  [Mac sideloading](https://learn.microsoft.com/en-us/office/dev/add-ins/testing/sideload-an-office-add-in-on-mac)

Use the [installation guide](../INSTALL.md) for the hosted beta. The beta
manifest has a separate ID from the localhost manifest so that installing or
updating the beta does not replace a developer's registration. Keep the beta ID
stable for upgrades. A package version `X.Y.Z-beta.N` uses four components in the
Office XML and macOS package. Increment the major component by one to meet Microsoft's 1.0 minimum. For example, `0.1.0-beta.1` maps to `1.1.0.1`.
[Office manifest version](https://learn.microsoft.com/en-us/javascript/api/manifest/version)

## Build and deploy

1. Run **Build beta assets** from the candidate commit. The workflow runs
   project checks and then uploads the `office-site` artifact. You can also
   build it locally with `bun install --frozen-lockfile` and
   `bun --bun run build`.
2. Deploy the artifact contents at the approved public HTTPS base URL, including
   any path prefix. Serve the build as static files. Keep the pane and command
   pages frameable in Word on the web. The pane, worker, and models share an
   origin, so they do not require a cross-origin wildcard. Preserve the built
   CSP and leave compressed model files as raw downloads.
3. Set the repository Actions variable `OFFICE_BASE_URL` to that base URL,
   without a filename, and rerun **Build beta assets** for the same commit.
   Microsoft tooling validates the generated XML, and the host check compares
   the deployed responses with the build, including command and pane URLs,
   icons, JavaScript and models. The workflow produces a manual-install bundle
   and builds an unsigned macOS package candidate.

The existing Senkanthal site can proxy this static directory once its operator
assigns a route. Configure the base URL after the route serves the build. For a
local production check, set the same environment variable and run:

```sh
bun --bun run manifest:production
bunx --no-install office-addin-manifest validate dist/manifest.xml
bun --bun run release:verify-host
```

## Qualify the downloads

- In Word on each platform intended for the release, verify the actual hosted
  manifest using the applicable steps in [INSTALL.md](../INSTALL.md). Confirm
  that the first install, same-version reinstall, upgrade and removal work.
  Repeat with managed settings only where IT has approved sideloading.
- Open Tamil Input, Magic Converter, and Settings from the ribbon. Use a
  disposable document to convert Bamini-formatted `jkpo;` to `தமிழ்` next to
  English and Unicode Tamil. Check run fonts, bold and italic, and Undo.
  Test selection and document-body conversion, stale-preview protection and
  insertion of `enna seikiraai` through Tamil Input.
- To ship a macOS package, sign it with a Developer ID Installer identity and
  notarize and staple it. The package builder accepts
  `MACOS_INSTALLER_IDENTITY` on a Mac with that identity in its keychain.
  Download the final package on a Mac and verify it through Installer and Word.
  The Actions installer smoke test checks file placement and replacement.
  [Apple package signing and notarization](https://developer.apple.com/documentation/xcode/packaging-mac-software-for-distribution)
- Record the tested commit, base URL, asset hashes, Word build and test outcomes
  in [VERIFICATION.md](VERIFICATION.md). Use the standalone manifest when an
  installer cannot be qualified. Mark any untested platform in the release notes.

## Publish

After qualification and the licensing review, use the tested commit to create
the matching beta tag and push it. Confirm the repository is public before a
public release. Keep the exact tested artifacts, regenerate `SHA256SUMS` after
signing and selecting the assets, and verify the checksums. Use [CHANGELOG.md](../CHANGELOG.md)
for the release notes and include the tested platforms and actual downloads.

Create the release as a prerelease with `gh release create`, passing
`--verify-tag --prerelease --latest=false` and the selected assets. Check for an
existing release first, and verify the published assets by downloading them and
checking their digests. The build workflow has read-only permissions and creates
workflow artifacts, so a tag push cannot publish unverified files.
