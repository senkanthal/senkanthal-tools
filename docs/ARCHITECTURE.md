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

The XML manifest registers two ribbon commands. The adapter requires WordApi 1.3 and checks the tracked range and latest body XML before applying a preview. The planner edits plain paragraphs in Flat OPC, retains formatting properties, and can match a legacy sequence across uniformly formatted runs. It refuses unsupported structures and mixed formatting in changed paragraphs. Whole-body writes require confirmation.

Legacy Tamil can share character codes with English. Check the preview and round-trip warnings before applying. Word paragraph events run after edits, so transliteration happens in the task pane and insertion is explicit. [Word range API](https://learn.microsoft.com/en-us/javascript/api/word/word.range) · [Word events](https://learn.microsoft.com/en-us/office/dev/add-ins/word/word-add-ins-events)
