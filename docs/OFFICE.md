# Office releases

## Hosting and distribution

GitHub Pages serves the Office pane, commands, icons, models and corresponding
source. GitHub Releases holds the installers, manifest and their checksums.
The Senkanthal website links to the Pages site and redirects download requests
to the exact release selected for a channel. The website has no copy of the
add-in build or installer binaries.

The add-in manifest uses `https://senkanthal.github.io/senkanthal-tools/versions/<tag>/`.
A tag's directory is immutable. Every resource loaded by a pane stays under
that version, including lazy chunks and model files. Version directories
remain available when the channel changes. GitHub Pages manages its CDN cache.
A cached channel pointer can briefly resolve to the previous complete version.
Version paths do not require a purge, and the website sends `Cache-Control: no-store`
on download redirects.

GitHub Pages adds no hosting charge for this public repository and has a
1 GB site-size limit and a soft 100 GB monthly bandwidth limit. The workflow
retains version snapshots, so watch site size as releases accumulate.
See [GitHub Pages limits](https://docs.github.com/en/pages/getting-started-with-github-pages/github-pages-limits).
A Vercel rewrite would couple the pane origin to the main site and add another
hop. Cloudflare Workers or R2 could provide custom caching and routing but
would add infrastructure or credentials with little benefit at this scale.

## Stage, verify and publish

1. Update the root and both workspace versions together. The supported forms
   are `X.Y.Z-beta.N`, `X.Y.Z-rc.N` and `X.Y.Z`. Commit the frozen lockfile.
   The workflow maps them to separate beta, prerelease and stable channels.
   Office and MSI versions preserve upgrade order from beta to RC to stable.
2. Select the release commit when dispatching **Office release** in **stage**
   mode. It runs project checks, validates the manifest, deploys the production
   version path, checks every hosted file and builds installer candidates.
   A stage updates the version path only. It leaves channel pointers alone.
3. Confirm install, upgrade, removal and the ability to open the hosted pane in
   Word using the final packages. Use a disposable document and compare the
   exact asset hashes. Verify a conversion preview, mixed text, formatting,
   Undo and Tamil Input. Record Word versions and limits in
   [VERIFICATION.md](VERIFICATION.md).
4. Sign the final macOS package using a Developer ID Installer identity,
   notarize and staple it. Test that final download on a Mac with Word. Use
   `MACOS_INSTALLER_IDENTITY` with the native builder on a signing Mac.
   Regenerate `SHA256SUMS` after any signing. The hosted macOS runner checks
   the payload and an earlier-version upgrade.
5. Tag the tested commit and publish the GitHub release with the candidate files
   and notes. Use `--prerelease --latest=false` for beta and RC releases, and
   `--verify-tag` to require the pushed tag. Run publication as a maintainer
   through GitHub or an authenticated GitHub CLI session. A release published
   with the workflow's default token does not trigger another workflow.
6. The **published** event rebuilds the tag, rejects changes to a deployed
   version path, deploys the complete Pages snapshot and moves the appropriate
   channel. Verify the release downloads and the website redirect.

## R2 publisher authentication

The `office-r2.yml` workflow builds the Office artifact locally and calls the
organization-owned reusable publisher workflow in `senkanthal-dist`. The
publishing job requests a short-lived GitHub OIDC token and the distribution
Worker verifies the repository, source workflow, tag or branch, environment,
and reusable workflow claims before creating a scoped upload session.

The protected `office-distribution` environment is retained for approval and
deployment protection. It does not need R2 access keys or a publisher-repository
checkout token. The publisher owns the R2 credentials centrally, and source
repositories never receive them.

## Roll back

Dispatch **Office release** in **rollback** mode with an earlier published
tag in the affected channel. The workflow reuses its stored version directory
and updates that channel only. Existing pinned manifests keep loading their
original version. To downgrade a client, remove the newer installation and
reinstall the earlier manifest or package after downloading it from its release.

## Local development

Use the local instructions in [README.md](../README.md). On Windows,
`bun run word:start` and `bun run word:stop` manage the development sideload.
The production manifest uses its own stable ID.
