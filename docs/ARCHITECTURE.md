# Architecture

The Vite build produces `index.html` for Word and `offline.html` for the standalone browser tool. Both use the same React features, shadcn/Base UI controls, and Tailwind themes. System appearance follows Word or the browser. The offline launcher serves built files on loopback.

| Path                             | Owns                                                                |
| -------------------------------- | ------------------------------------------------------------------- |
| `apps/office-addin/src/features` | Transliteration UI, font conversion, and the model worker           |
| `apps/office-addin/src/office`   | Word capability checks, live selection tracking, and OOXML planning |
| `packages/transliteration`       | Lekhani runner, Tamil assets, and composition                       |
| `apps/office-addin/tests`        | Bun unit tests and Playwright browser tests                         |
| `tooling`                        | Offline launcher and production manifest                            |

## Text and network

Text stays in the pane, the local worker, or Word. The encoding package runs in the pane. The worker lazy-loads bundled Lekhani assets from the same origin and reuses its runner. It drops stale results during rapid input. The Word entry loads Office.js from Microsoft. The offline entry loads only local assets. [Office.js initialization](https://learn.microsoft.com/en-us/office/dev/add-ins/develop/connect-to-javascript-frameworks)

## Word writes

The ribbon opens separate Tamil Input, Magic Converter, and Settings panes. The adapter uses WordApi 1.3 to track the selection or body range and compares the current location, body OOXML, and relevant style, theme, and editing settings before writing.

Magic Converter resolves direct, inherited, and theme font metadata from OOXML and passes text and font families to an Office-independent detector. The detector uses engine mappings and round-trip checks. A replacement sequence that crosses formatting runs takes the formatting of its first source glyph, while separable sequences can retain their own formatting. The planner blocks writes to ranges with unsupported structural markup, such as tables, fields, linked content, revisions, and document bodies with headers, footers, notes, or multiple sections. Whole-body writes require confirmation.

Legacy Tamil and English can share character codes. Review the inferred rows and preview, especially when using the override on a selection. Word paragraph events run after edits, so transliteration happens in the task pane and insertion is explicit. [Word range API](https://learn.microsoft.com/en-us/javascript/api/word/word.range) · [Word events](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-events)
