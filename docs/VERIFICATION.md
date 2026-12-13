# Verification

## v0.1.0-beta.1 release candidate

The [hosted Office build](https://senkanthal.org/office/) came from
Senkanthal Tools commit `7fe88b7` and site commit `4f5e656`. The generated XML
passed Microsoft's validator, and 37 HTTPS responses matched the local build.

Windows desktop Word 16.0.20625.20174 passed the hosted manifest lifecycle test
using Microsoft's Office Add-in developer sideloading tool:

- Installed test manifest version `1.1.0.0` and opened the hosted Tamil Input pane.
- Replaced the registration with release manifest version `1.1.0.1` under the
  same add-in ID. After restarting Word, the updated ribbon label appeared and
  Magic Converter opened.
- Unregistered the beta, restarted Word and confirmed its ribbon was absent in
  a new blank document. The existing localhost registration remained in place.

The Windows shared-folder catalog path, the macOS package and Word on the web
upload still need native verification.

## Windows desktop Word

Word 16.0.20625.20174 x64 with WebView2 on Windows.

- The Senkanthal ribbon showed Tamil Input, Magic Converter, and Settings. Magic Converter opened its own pane and inherited the dark Office theme.
- Tamil Input suggested and inserted `என்ன செய்கிறாய்` for `enna seikiraai`.
- In a disposable document, Magic Converter converted five Bamini characters across mixed-format runs. It reported 14 unchanged characters and skipped three ambiguous characters. Inspection of the saved OOXML verified the Unicode target font, bold and italic properties on the converted text, and the original English text and colour. Word Undo restored the legacy text.
- Automated OOXML fixtures cover inherited fonts, reversible mappings, formatting boundaries, and unsupported structures.

Microsoft lists the shared WordApi 1.3 requirement set for Windows, macOS, and Word on the web. Native verification of this change covered Windows. macOS, Word on the web, coauthoring, and complex document fidelity remain unverified.

## Automated checks

`bun --bun run check` checks formatting, lint, types, unit tests, unused code, and the production build. `bun run manifest:validate` checks the development XML with Microsoft’s validator. Playwright covers both entries, keyboard selection, and the Word adapter with mocked Office APIs. It checks selection-driven analysis, stable Convert control placement while the analysis changes, the themed scrollbar, and the target font selector.

The offline test starts with a fresh Chromium context, blocks non-loopback requests, and exercises both tools and the clipboard. It observed zero external requests.

`bun audit --production` reported zero vulnerabilities. The full audit reports advisories in transitive dependencies of the Office debugging CLI, which stays in development dependencies.

## Benchmark

Run `bun --bun run bench` for local inference and encoding timings. On Windows x64 with a Ryzen 7 7445HS and Bun 1.4.5, the 702,374-byte Tamil model initialized in 138 ms. First inference took 19 ms, and six uncached words took 4–13 ms each. Bamini conversion of 90,000 UTF-16 code units took 33 ms. Disk assets were local and WASM SIMD was enabled.
