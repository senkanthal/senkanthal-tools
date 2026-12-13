# Verification

## Desktop Word

Word 16.0.20625.20174 x64 with WebView2 on Windows.

- Both ribbon commands opened the expected tool. System and Light appearances rendered in the pane.
- Tamil Input suggested and inserted `என்ன செய்கிறாய்` for `enna seikiraai`.
- Selection conversion left adjacent text in place. Confirmed Bamini-to-Unicode whole-body conversion worked in a plain document. Undo restored the original in both cases.
- A manual page break blocked a whole-body write and left the preview available to copy.

macOS, Word on the web, and mobile remain unverified. The automated OOXML tests cover formatting and range safety without exercising those hosts. Coauthoring and complex document fidelity have not been qualified.

## Automated checks

`bun --bun run check` checks formatting, lint, types, unit tests, unused code, and the production build. `bun run manifest:validate` checks the development XML with Microsoft’s validator. Playwright covers both entries, keyboard selection, themes, and the Word adapter with mocked Office APIs.

The offline test starts with a fresh Chromium context, blocks non-loopback requests, and exercises both tools and the clipboard. It observed zero external requests.

`bun audit --production` reported zero vulnerabilities. The full audit reports advisories in transitive dependencies of the Office debugging CLI, which stays in development dependencies.

## Benchmark

Run `bun --bun run bench` for local inference and encoding timings. On Windows x64 with a Ryzen 7 7445HS and Bun 1.4.5, the 702,374-byte Tamil model initialized in 138 ms. First inference took 19 ms, and six uncached words took 4–13 ms each. Bamini conversion of 90,000 UTF-16 code units took 33 ms. Disk assets were local and WASM SIMD was enabled.
