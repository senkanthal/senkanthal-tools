# Senkanthal Tools

Tamil font conversion and Tanglish typing for Microsoft Word. Both tools also run in an offline browser.

## Install the beta

See [INSTALL.md](INSTALL.md) for desktop Word and Word on the web. Senkanthal
Tools uses Office sideloading for beta testing. See the [privacy page](apps/office-addin/public/support.html)
for details about on-device processing.

## Run locally

Use Bun from `.bun-version` and Node.js 26 for the Office tools.

```sh
bun install --frozen-lockfile
bun run certs
bun --bun run dev
```

In another terminal, run `bun run word:start`. Open **Tamil Input**, **Magic Converter**, or **Settings** on the **Senkanthal** ribbon. Use `bun run word:stop` to remove the sideload registration.

## Use offline

```sh
bun --bun run build
bun run offline
```

Open [Senkanthal Tools Offline](http://127.0.0.1:3002/). The built files and Bun are enough to launch it without internet. Copy the result into any application. For another computer, copy `apps/office-addin/dist` and `tooling/serve-offline.ts`, then run `bun serve-offline.ts /path/to/dist`.

## Encodings and fonts

Magic Converter supports Unicode, Bamini, Keyman, STMZH, STMZH ANSI, TAB and
TSCII. Font detection recognizes names such as Bamini, TamilBible, STMZH - 066,
TABMylai and TSCu_Paranar. Use an installed target font for legacy output. The
default Unicode target is Nirmala UI on Windows and Tamil Sangam MN on Mac.

## Shortcuts

- **Tamil Input** uses Alt+↑/↓ to highlight a candidate and Alt+Enter to select it. Ctrl+Enter or Command+Enter inserts the result when Word is connected.
- **Magic Converter** analyzes selected text or the document body, previews eligible conversions, and reports the result. For incorrectly formatted legacy Tamil, select that passage and explicitly override font detection. The offline pane converts pasted text using a selected encoding pair.
- **Appearance** offers System, Light, and Dark in both modes.

## Checks

```sh
bun --bun run check
bun run manifest:validate
bunx --no-install playwright install chromium
bun run test:browser
```

[Office and release](docs/OFFICE.md) · [Architecture](docs/ARCHITECTURE.md) · [Verification](docs/VERIFICATION.md) · [Licensing](docs/LICENSING.md)
