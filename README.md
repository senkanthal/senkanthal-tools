# Senkanthal Tools

Tamil font conversion and Tanglish typing for Microsoft Word. Both tools also run in an offline browser.

## Run locally

Use Bun from `.bun-version` and Node.js 26 for the Office tools.

```sh
bun install --frozen-lockfile
bun run certs
bun --bun run dev
```

In another terminal, run `bun run word:start`. Open **Tamil Input** or **Font Converter** on the **Senkanthal** ribbon. Use `bun run word:stop` to remove the sideload registration.

## Use offline

```sh
bun --bun run build
bun run offline
```

Open [Senkanthal Tools Offline](http://127.0.0.1:3002/). The built files and Bun are enough to launch it without internet. Copy the result into any application. For another computer, copy `apps/office-addin/dist` and `tooling/serve-offline.ts`, then run `bun serve-offline.ts /path/to/dist`.

## Shortcuts

- **Tamil Input** uses Alt+↑/↓ to highlight a candidate and Alt+Enter to select it. Ctrl+Enter or Command+Enter inserts the result when Word is connected.
- **Font Converter** previews the selected encoding pair before writing to Word. Select legacy Tamil separately where its character codes overlap English.
- **Appearance** offers System, Light, and Dark in both modes.

## Checks

```sh
bun --bun run check
bun run manifest:validate
bunx --no-install playwright install chromium
bun run test:browser
```

[Office and release](docs/OFFICE.md) · [Architecture](docs/ARCHITECTURE.md) · [Verification](docs/VERIFICATION.md) · [Licensing](docs/LICENSING.md)
