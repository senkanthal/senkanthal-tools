# Verification

## v0.1.0-beta.1 release candidate

The generated manifest passed Microsoft's validator. The HTTPS readiness
check failed because the add-in was absent from the candidate Senkanthal site
path. The release manifest, Windows shared-folder installation, Mac package
installation and Word on the web upload still need native verification. The
Windows desktop evidence below covers the existing localhost development add-in.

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
