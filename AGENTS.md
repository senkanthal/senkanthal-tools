# Contributing

## Toolchain

- Use the Bun version in `.bun-version`. Install with `bun install --frozen-lockfile`.
- Use Node.js 26 for the Microsoft Office CLI and Playwright. Prefer Bun to run project scripts. The unit tests, offline launcher, and benchmark use the Bun runtime.
- Use published dependency versions and GitHub Actions release tags. Update `bun.lock` with Bun.

## Code

- Use TypeScript and the `@/` alias for task-pane source imports. Import across workspaces by package name.
- Keep Office.js and OOXML operations in `apps/office-addin/src/office`. Keep Lekhani loading and composition in `packages/transliteration`.
- Use the existing shadcn/Base UI components and semantic Tailwind tokens. Keep unit tests and browser tests in their respective test folders.
- Keep document text and typed input on-device. Preserve the selection checks and conversion preview before applying OOXML. Verify new APIs against the Word requirement set.
- Keep upstream code, assets, and notices intact.

## Checks and commits

- Run `bun --bun run check`. For add-in changes, also run `bun run manifest:validate` and `bun run test:browser` after building. Report which checks ran in Word.
- The `prepare` script installs Husky. Its hooks run local lint-staged and Commitlint binaries.

## Skills

Restore the project skills to `.agents/skills/` using the universal target.

```sh
bunx --bun skills install --frozen-lockfile --agent universal
```

Keep `skills-lock.json` in Git. Add project skills with `bunx --bun skills add <source> --skill <name> --agent universal`. Keep installed skills under `.agents/`.
